#!/usr/bin/env python3
"""转换结果校验。数量或内容对不上就非零退出，防止静默丢东西。

检查项：
  1. docx 包内所有 XML 格式合法
  2. 公式数量：源文件里数出来的块公式/行内公式，与 docx 里的实际数量一致
     （omml 模式比 <m:oMath>/<m:oMathPara>；latex 模式比 MathSource 文本 run）
  3. 核对中文、正文数值与单位，排除公式和缺图占位提示
  4. 公式编号连续性
  5. 无残留内部标记、无泄漏的 markdown 语法、公式里无可见 &
  6. OOXML 结构：表格单元格必须含段落、相邻表格不得直接拼接
"""
import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
from collections import Counter
from itertools import zip_longest
from xml.etree import ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import post  # noqa: E402
import captions
from md2docx import _nodes, parse_markdown
from source_model import CELL, NOTE, OBJECT, W, markdown_model, docx_text


def _console_safe():
    """Windows GBK 控制台打印 GBK 之外的字符会 UnicodeEncodeError，掩盖真实报错。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors='replace')
        except Exception:
            pass


def cjk(t):
    return ''.join(c for c in t if '\u4e00' <= c <= '\u9fff')


# 数值可以跨多个不同字体的 run。先还原阅读顺序，再比较正负号、小数、指数和相邻单位。
NUMBER = re.compile(r'(?:[+±∓−-][ \t\u00a0]*)?(?:\d+(?:[.,]\d+)*|\.\d+)(?:[eE][+−-]?\d+)?'
                    r'(?:[ \t\u00a0]*[a-zA-ZµμΩ℃℉°%％‰]+(?:[ \t\u00a0]*[/·][ \t\u00a0]*[a-zA-ZµμΩ]+)*)?')

# 按可见原文提取计量值，独立于图号解析。即使错误的 REF 及其缓存、书签全部吻合，
# 也不能让原稿的 9,000、9 ± 0.2 或 9~15 mg/L 随图号改变。
VALUE = r'\d+(?:[.,．]\d+)*'
# 不跨段落、单元格或脚注拼接相邻数值，允许数字和单位之间的不换行空格。
SPACE = r'[^\S\r\n\x1f\x1e]*'
INTERVAL = rf'{SPACE}[~～至–—－-]{SPACE}[+−-]?'
MEASURED = re.compile(
    rf'(?<!\d)(?:{VALUE}{SPACE}(?:[±∓]|\+/-|-/\+){SPACE}{VALUE}'
    rf'|{VALUE}(?:{INTERVAL}{VALUE})?{SPACE}{captions.QUANTITY}'
    rf'|(?:{VALUE}{INTERVAL})?\d+(?:[.,．]\d+)+)')


def check_measures(expected, displayed, fail):
    for left, right in zip_longest(MEASURED.finditer(expected), MEASURED.finditer(displayed)):
        a, b = (''.join(m[0].split()) if m else '无' for m in (left, right))
        if a != b:
            fail.append('图表编号改变了正文数字或单位：原稿 %s，成品 %s' % (a, b))
            return


def expanded_markers(prepared):
    """脚注定义可能被引用多次或未被引用。按 Pandoc 实际展开的次数核对域和占位。"""
    if '[^' not in prepared or '⟦' not in prepared:
        return prepared
    blocks = parse_markdown(prepared, quiet=True)['blocks']
    return '\n'.join(_nodes(blocks, 'Str'))


def numeric_values(text):
    cell = note = 0
    for part in re.split('([' + CELL + NOTE + '])', text):
        if part == CELL:
            cell += 1
        elif part == NOTE:
            note += 1
        else:
            for match in NUMBER.finditer(part):
                yield cell, note, ''.join(match[0].split())


def check_numbers(expected, actual, fail):
    for left, right in zip_longest(numeric_values(expected), numeric_values(actual)):
        if left != right:
            if left and right and left[:2] != right[:2]:
                fail.append('正文数字所在单元格或脚注不符：原稿 %s，成品 %s' % (left[2], right[2]))
            else:
                fail.append('正文数字或单位不符：原稿 %s，成品 %s' %
                            (left[2] if left else '无', right[2] if right else '无'))
            return


def check_anchors(parts, template, issues):
    """汇总正文、脚注和模板保留部分的书签。外部链接的片段不指向本文档。"""
    rel = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    names, targets = Counter(), set()
    documents = list(parts.values())
    if template:
        with zipfile.ZipFile(template) as z:
            documents.append(z.read('word/document.xml'))
    for xml in documents:
        root = ET.fromstring(xml)
        names.update(b.get(W + 'name') for b in root.iter(W + 'bookmarkStart') if b.get(W + 'name'))
        targets.update(link.get(W + 'anchor') for link in root.iter(W + 'hyperlink')
                       if not link.get(rel) and link.get(W + 'anchor'))
    missing = sorted(targets - names.keys() - {'_top'})
    duplicate = sorted(name for name, count in names.items() if count > 1)
    if missing:
        issues.append('文内链接找不到书签: %s' % '、'.join(missing[:5]))
    if duplicate:
        issues.append('书签名称重复，请使用不同的标识: %s' % '、'.join(duplicate[:5]))


def check_images(archive, parts, expected, fail):
    """按图片描述中的原路径找到引用关系，核对实际嵌入文件，重复引用只读一次。"""
    if not expected:
        return
    embed = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
    seen, hashes = set(), {}
    files = set(archive.namelist())
    for name, xml in parts.items():
        rels = name.replace('word/', 'word/_rels/') + '.rels'
        if rels not in files:
            continue
        targets = {r.get('Id'): r.get('Target') for r in ET.fromstring(archive.read(rels))}
        for drawing in ET.fromstring(xml).iter(W + 'drawing'):
            info = drawing.find('.//{http://schemas.openxmlformats.org/drawingml/2006/picture}cNvPr')
            path = info.get('descr') if info is not None else None
            if path not in expected:
                continue
            blip = drawing.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
            target = targets.get(blip.get(embed)) if blip is not None else None
            media = 'word/' + (target or '')
            if media not in hashes and media in files:
                hashes[media] = hashlib.sha256(archive.read(media)).hexdigest()
            seen.add(path)
            if hashes.get(media) != expected[path]:
                fail.append('嵌入图片与原图不符: %s' % path)
    for path in sorted(expected.keys() - seen):
        fail.append('未找到原图对应的绘图对象: %s' % path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src_md')
    ap.add_argument('out_docx')
    ap.add_argument('--math-mode', default='omml')
    ap.add_argument('--number', default='all', choices=['all', 'tag', 'none'])
    ap.add_argument('--prepared-md', help='预处理 Markdown，用于核对已解析图片及引用')
    ap.add_argument('--pre-report', help='预处理报告，用于核对 Obsidian 图片内容')
    ap.add_argument('--template', help='正文将插入的 DOCX 模板，用于核对跨模板链接')
    ap.add_argument('--number-captions', action='store_true')
    ap.add_argument('--strict', action='store_true')
    ap.add_argument('--bibliography')
    ap.add_argument('--csl')
    a = ap.parse_args()
    _console_safe()

    fail = []
    warn = []

    # ---- 源文件侧清点（先规整数学块，再用 Pandoc 文档结构计数）----
    # utf-8-sig 与 pre.py 口径一致，否则带 BOM 时两侧首行标题判定不一致
    raw = open(a.src_md, encoding='utf-8-sig').read()
    source = markdown_model(raw, a.bibliography, a.csl, a.number, a.number_captions, a.src_md)
    n_block, n_inline, n_tag = source['block'], source['inline'], source['tag']

    z = zipfile.ZipFile(a.out_docx)

    # ---- 1. XML 合法性 ----
    for n in z.namelist():
        if n.endswith(('.xml', '.rels')):
            try:
                ET.fromstring(z.read(n))
            except Exception as e:
                fail.append('XML 非法 %s: %s' % (n, str(e)[:60]))

    # 与 post.py 一致地归一化自闭合标签，否则 pandoc 的 ` />` 会让下面的
    # 字面正则静默漏掉一半匹配
    parts = {n: z.read(n) for n in ('word/document.xml', 'word/footnotes.xml',
                                    'word/endnotes.xml') if n in z.namelist()}
    if a.pre_report:
        with open(a.pre_report, encoding='utf-8') as report:
            check_images(z, parts, json.load(report).get('image_hashes', {}), fail)
    s = ''.join(post.normalize_xml(value.decode('utf-8')) for value in parts.values())
    z.close()

    # ---- 2. 公式数量 ----
    # 行间公式最终形态：EquationNumbered（带右编号，靠制表位排版）
    #                或 EquationPara（不编号，居中）
    # 两者都含一个内联 m:oMath（omml 模式）或一个 $$ 文本 run（latex 模式）
    paras = re.findall(r'<w:p(?:\s[^>]*)?>.*?</w:p>|<w:p\s*/>', s, re.S)

    def is_disp(p):
        st = re.search(r'<w:pStyle w:val="(EquationNumbered|EquationPara)"/>', p)
        if not st:
            return False
        if a.math_mode == 'omml':
            return '<m:oMath' in p
        return any(t.startswith('$$') for t in re.findall(
            r'<w:rStyle w:val="MathSource"/></w:rPr><w:t[^>]*>(.*?)</w:t>', p, re.S))

    disp_paras = [p for p in paras if is_disp(p)]
    got_block = len(disp_paras)
    if a.math_mode == 'omml':
        got_all = s.count('<m:oMath>')
    else:
        got_all = len(re.findall(r'<w:rStyle w:val="MathSource"/></w:rPr>'
                                 r'<w:t[^>]*>.*?</w:t>', s, re.S))
    got_inline = got_all - got_block
    # 带编号的公式必须保留 m:oMathPara（display 规格容器），否则 Word 把公式
    # 按行内紧凑规格排版：Σ 上下限挪到右下、分数缩成小分式。
    if a.math_mode == 'omml':
        bad_wrap = sum(1 for p in paras
                       if '<w:pStyle w:val="EquationNumbered"/>' in p
                       and '<m:oMathPara' not in p)
        if bad_wrap:
            fail.append('%d 个带编号公式丢失 m:oMathPara，公式被降级为行内规格' % bad_wrap)
    if got_block != n_block:
        fail.append('块公式数量不符: 源 %d -> 产出 %d（很可能有公式被静默吞掉）'
                    % (n_block, got_block))
    if got_inline != n_inline:
        fail.append('行内公式数量不符: 源 %d -> 产出 %d' % (n_inline, got_inline))

    # ---- 3. 正文、数值和单位比对 ----
    scripts = []
    visible_text = docx_text(parts, scripts, source['equation_tags'])
    if scripts != source['scripts']:
        fail.append('正文或脚注中上下标的内容、类型或顺序不符')
    placeholder = re.compile(r'［待插入图片：([^］]*)］')
    missing_images = placeholder.findall(visible_text)
    actual_text = placeholder.sub(OBJECT, visible_text)
    if source['caption_numbers']:
        check_measures(source['text'], actual_text, fail)
        # 对其余数字，只允许真实的图表域用题注原号参加比对。
        actual_text = placeholder.sub(OBJECT, docx_text(
            parts, equation_tags=source['equation_tags'], caption_numbers=source['caption_numbers']))
    check_numbers(source['text'], actual_text, fail)
    missing_angles = Counter(source['angles']) - Counter(re.findall(r'<[^<>\n]+>', actual_text))
    if missing_angles:
        fail.append('正文尖括号内容缺失或改变: %s' % list(missing_angles)[:5])
    # 跨行间公式的链接可能拆成多段，只检查是否少于原稿。
    if len(re.findall(r'<w:hyperlink\b', s)) < source['links']:
        fail.append('正文超链接缺失')
    check_anchors(parts, a.template, fail if a.strict else warn)
    if len(re.findall(r'<w:(?:footnote|endnote)Reference\b', s)) != source['notes']:
        fail.append('脚注引用数量与原稿不符')
    x, y = cjk(source['text']), cjk(actual_text)
    if x != y:
        import difflib
        sm = difflib.SequenceMatcher(None, x, y)
        diffs = [(t, x[i1:i2], y[j1:j2])
                 for t, i1, i2, j1, j2 in sm.get_opcodes() if t != 'equal']
        # 后处理主动插入的「图占位」提示文字不算差异
        real = [d for d in diffs if not (d[0] == 'insert' and '图占位' in d[2])]
        if real:
            fail.append('中文正文不一致（相似度 %.4f），前 5 处差异:' % sm.ratio())
            for t, u, v in real[:5]:
                fail.append('    %-7s 源=%r 产出=%r' % (t, u[:40], v[:40]))

    # ---- 4. 公式编号 ----
    nums, labels = [], {}
    for p in paras:
        if '<w:pStyle w:val="EquationNumbered"/>' not in p:
            continue
        m = re.search(r'（(\d+(?:-\d+)?)）\s*$', post.plain(p))
        if m:
            nums.append(m.group(1))
            bookmark = re.search(r'w:name="(eq_\d+)"', p)
            if bookmark:
                labels[bookmark.group(1)] = m.group(1)
    # 公式编号必须靠制表位排版。正文里的内容表格是合法的，只查「疑似公式编号表格」：
    # 单行、含公式、且某个单元格是「（n）」——那种会在 Word/WPS 里显示屏幕虚框。
    eqtbl = 0
    for t in re.findall(r'<w:tbl>.*?</w:tbl>', s, re.S):
        if t.count('<w:tr') == 1 and '<m:oMath' in t \
                and re.search(r'（[\d\-]+）', re.sub(r'<[^>]+>', '', t)):
            eqtbl += 1
    if eqtbl:
        fail.append('有 %d 个疑似公式编号表格，Word/WPS 会显示屏幕虚框，应改用制表位' % eqtbl)
    want = {'all': n_block, 'tag': n_tag, 'none': 0}[a.number]
    if len(nums) != want:
        fail.append('公式编号个数不符: --number %s 期望 %d 个 -> 实际 %d 个'
                    % (a.number, want, len(nums)))
    # 编号书签与 REF 引用必须一一对得上，否则 Word 里会显示「错误!未定义书签」
    names = re.findall(r'<w:bookmarkStart\b[^>]*\bw:name="(eq_\d+)"', s)
    bmks = set(names)
    refs = re.findall(r'w:instr=" REF (eq_\d+) ', s)
    if len(bmks) != len(names):
        fail.append('公式书签重名，请检查标题自定义标识是否与 eq_数字 冲突')
    if len(bmks) != len(nums):
        fail.append('编号书签 %d 个，编号 %d 个' % (len(bmks), len(nums)))
    dangling = set(refs) - bmks
    if dangling:
        fail.append('REF 域指向不存在的书签（Word 会显示"错误!未定义书签"）: %s'
                    % sorted(dangling)[:5])
    # 编号连续性（plain 样式下应为 1..N）。脚注存储在另一 XML 部件中，
    # 拼接后的段落顺序不等于源文档编号顺序；同时检查编号与书签绑定，防止换号漏检。
    if nums and all(x.isdigit() for x in nums):
        ints = [int(x) for x in nums]
        if sorted(ints) != list(range(1, len(ints) + 1)):
            fail.append('公式编号非 1..N 连续，前 20 个: %s' % ints[:20])
        for bookmark, label in labels.items():
            if bookmark != 'eq_' + label:
                fail.append('公式书签与编号不符: %s -> %s' % (bookmark, label))
    actual_refs = []
    for value in parts.values():
        for field in ET.fromstring(value).iter(W + 'fldSimple'):
            match = re.search(r'\bREF (eq_\d+)\b', field.get(W + 'instr', ''))
            if match:
                target, cached = match.group(1), ''.join(field.itertext())
                actual_refs.append((target, cached))
                if labels.get(target) != cached:
                    fail.append('REF 引用目标与缓存值不符: %s -> %s' % (target, cached))

    # ---- 5. 残留物 ----
    if '⟦' in s:
        fail.append('残留内部标记 %d 处' % s.count('⟦'))
    if any(post.AMP_RUN.search(arr) for arr in re.findall(r'<m:eqArr>.*?</m:eqArr>', s, re.S)):
        fail.append('公式里有未处理的 aligned 对齐符')
    if a.math_mode == 'omml':
        literal_amps = sum((e.text or '').count('&') for value in parts.values()
                           for e in ET.fromstring(value).iter(
                               '{http://schemas.openxmlformats.org/officeDocument/2006/math}t'))
        if literal_amps < source['ampersands']:
            fail.append('公式中的字面量 & 丢失: 源 %d -> 产出 %d'
                        % (source['ampersands'], literal_amps))
    expected_missing = missing_images
    prepared = None
    if a.prepared_md:
        prepared = expanded_markers(open(a.prepared_md, encoding='utf-8').read())
        expected_missing = [post.missing_name(m) for m in post.MISSING_IMAGE.finditer(prepared)]
        if sorted(expected_missing) != sorted(missing_images):
            fail.append('缺图占位的文件名或数量不符: 预期 %d 处 -> 产出 %d 处'
                        % (len(expected_missing), len(missing_images)))
        expected_refs = re.findall(r'⟦EQREFN?:(eq_\d+)\\?\|([^⟧]+)⟧', prepared)
        if sorted(expected_refs) != sorted(actual_refs):
            fail.append('REF 引用目标、数量或缓存值与预处理结果不符')
    if a.number_captions:
        # 单独调用 verify.py 时也要核对 REF 域。此处只生成结构预期，不参与正文取值。
        if prepared is None:
            prepared = expanded_markers(captions.prepare(raw, {}))
        fail.extend(captions.verify(prepared, parts, fail if a.strict else warn))
    expected_images = source['images'] + max(0, source['wiki_images'] - len(expected_missing))
    drawings = sum(len(ET.fromstring(value).findall(
        './/{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing'))
        for value in parts.values())
    if drawings != expected_images:
        fail.append('图片数量不符: 源 %d -> 产出 %d' % (expected_images, drawings))
    # 检查 LaTeX 是否泄漏成纯文本前，先剔除行内代码/代码块（pandoc 给它们套
    # VerbatimChar 样式）。代码段里出现 $$ / \begin{ 是合法的，比如文档在讲语法本身。
    s_nocode = re.sub(r'<w:r>(?:(?!</w:r>).)*?<w:rStyle w:val="VerbatimChar"/>'
                      r'(?:(?!</w:r>).)*?</w:r>', '', s, flags=re.S)
    s_nocode = re.sub(r'<w:p(?:\s[^>]*)?>(?:(?!</w:p>).)*?'
                      r'<w:pStyle w:val="SourceCode"/>(?:(?!</w:p>).)*?</w:p>',
                      '', s_nocode, flags=re.S)
    plain_all = re.sub(r'<[^>]+>', '', s_nocode)
    if a.math_mode == 'omml':
        for pat, why in [(r'\\begin\{', '裸露的 \\begin'),
                         (r'\\mathrm\{', '裸露的 \\mathrm'),
                         (r'\$\$', '裸露的 $$')]:
            k = len(re.findall(pat, plain_all))
            if k:
                fail.append('%s 以纯文本出现 %d 次（公式未被编译）' % (why, k))
    if re.search(r'(^|\n)#{2,}\s', plain_all):
        fail.append('裸露的 markdown 标题语法')

    # ---- 6. OOXML 结构 ----
    tcs = re.findall(r'<w:tc>.*?</w:tc>', s, re.S)
    bad_tc = sum(1 for t in tcs if '<w:p' not in t)
    if bad_tc:
        fail.append('%d 个表格单元格不含段落（Word 会报文件损坏）' % bad_tc)
    if '</w:tbl><w:tbl>' in s:
        warn.append('存在直接相邻的表格，Word 会把它们合并成一个')

    # ---- 输出 ----
    print('[verify] 块公式 %d/%d  行内公式 %d/%d  右编号 %d/%d  公式引用 %d  汉字 %d/%d'
          % (got_block, n_block, got_inline, n_inline, len(nums), want,
             len(refs), len(y), len(x)))
    if a.number_captions:
        print('[verify] 自动编号的图 %d  表 %d  图表引用 %d'
              % (s.count(' SEQ Figure '), s.count(' SEQ Table '), s.count(' REF cap_')))
    for w in warn:
        print('[verify] 注意: %s' % w)
    if fail:
        for f in fail:
            print('[verify] 失败: %s' % f)
        return 1
    print('[verify] 全部检查通过')
    return 0


if __name__ == '__main__':
    sys.exit(main())
