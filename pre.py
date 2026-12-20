#!/usr/bin/env python3
"""Markdown 预处理器：把 Obsidian / LaTeX 风格的 md 规整成 pandoc 能干净吃下的形式。

处理项：
  1. \rm / \bf / \it / \sf / \tt  ->  \mathrm / \mathbf / ...   (texmath 不支持老式字体命令，
     遇到就整块公式退化成 LaTeX 原文，这是"公式变成代码"的首要原因)
  2. \tag{n}  ->  从公式里摘掉，改成段落末尾的 ⟦EQNO:n⟧ 标记，交给 post.py 做右对齐编号
  3. \boxed{...} 保留原生数学分组，由 pandoc 输出 OMML 方框
  4. Obsidian ![[图片]] -> 标准 ![](真实路径)，并在附件目录里搜索文件
  5. 标题层级归一化：修正 ### 下面挂 ## 这类倒挂
  6. 【图占位N：说明】 -> 独立段落 + 图题占位

用法: python3 pre.py 输入.md 输出.md [--assets 附件搜索目录 ...]
"""
import argparse
import hashlib
import json
import os
import re
import stat
import sys
from collections import Counter
from functools import lru_cache
from pathlib import Path
from urllib.parse import quote


def _console_safe():
    """Windows GBK 控制台打印 ⟦⟧ 等私用符号（或 GBK 之外的生僻字）会
    UnicodeEncodeError，把真正的报错/警告变成二次崩溃。降级为替换字符。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors='replace')
        except Exception:
            pass

# ---------------------------------------------------------------- 数学区域切分

# 一次扫描所有定界符，避免先替换一种语法时改写另一种公式内部的内容。
MATH = re.compile(
    r'(?<!\\)\$\$(?P<display>.+?)(?<!\\)\$\$'
    r'|(?<![\$\\])\$(?!\$)(?P<inline>(?:[^\$\n]|\\\$)+?)(?<!\\)\$(?!\$)'
    r'|(?<!\\)\\\[(?P<bracket>.+?)(?<!\\)\\\]'
    r'|(?<!\\)\\\((?P<paren>.+?)(?<!\\)\\\)'
    r'|(?<!\\)\\begin\{(?P<env>equation\*?)\}(?P<equation>.+?)\\end\{(?P=env)\}',
    re.S)
DISPLAY_DELIMITER = re.compile(r'(?<!\\)(?:\$\$|\\[\[\]]|\\(?:begin|end)\{equation\*?\})')
CITATION_NUMBERS = re.compile(r'[ \t]*\d+(?:[ \t]*[,，、–—~～-][ \t]*\d+)*[ \t]*')

# 代码区域：围栏代码块 + 行内代码。必须先摘出来，否则文档里只要出现讨论 $ 或 $$
# 的代码段（技术文档里很常见），就会被当成公式定界符，导致后面所有公式配对错位。
CODE_RE = re.compile(
    r'(?P<fence>^(?P<f>```+|~~~+)[^\n]*\n.*?^(?P=f)[ \t]*$)'
    r'|(?P<comment><!--.*?-->)'
    r'|(?P<inline>(?P<t>`+)(?!`).+?(?<!`)(?P=t)(?!`))',
    re.S | re.M)


def split_code(text):
    """把文本切成 [(是否代码, 片段), ...]，代码片段不参与公式识别。"""
    spans = [(m.start(), m.end()) for m in CODE_RE.finditer(text)]
    indented = []
    # 缩进代码按容器缩进判断；列表正文和多行数学中的缩进不是代码。
    offset, base, in_math, blank, code_start = 0, 0, False, True, None
    span_index = 0
    for line in text.splitlines(keepends=True):
        end = offset + len(line)
        while span_index < len(spans) and spans[span_index][1] <= offset:
            span_index += 1
        protected = (span_index < len(spans) and spans[span_index][0] <= offset
                     and spans[span_index][1] > offset)
        indent = len(line.expandtabs(4)) - len(line.expandtabs(4).lstrip(' '))
        empty = not line.strip()
        if code_start is not None:
            if empty or indent >= base + 4:
                offset = end
                continue
            indented.append((code_start, offset))
            code_start = None
        if not protected and not in_math and not empty:
            if indent < base:
                base = 0
            marker = re.match(r'^\s*(?:[-+*]|\d+[.)])\s+', line)
            if marker:
                base = len(marker.group(0).expandtabs(4))
            elif blank and indent >= base + 4:
                code_start = offset
                offset = end
                continue
        # 同一行可能同时含行内代码和真正的数学，不能整行跳过。
        cursor, delimiters, j = offset, 0, span_index
        while j < len(spans) and spans[j][0] < end:
            start, stop = spans[j]
            delimiters += len(DISPLAY_DELIMITER.findall(text[cursor:max(cursor, start)]))
            cursor = min(end, max(cursor, stop))
            j += 1
        delimiters += len(DISPLAY_DELIMITER.findall(text[cursor:end]))
        if delimiters % 2:
            in_math = not in_math
        blank = empty
        offset = end
    if code_start is not None:
        indented.append((code_start, len(text)))
    spans = sorted(spans + indented)
    parts, pos = [], 0
    for start, end in spans:
        if end <= pos:
            continue
        if start > pos:
            parts.append((False, text[pos:start]))
        parts.append((True, text[max(start, pos):end]))
        pos = end
    if pos < len(text):
        parts.append((False, text[pos:]))
    return parts


def map_noncode(text, fn):
    """对非代码片段套用函数，代码片段原样保留。

    图片 wikilink、【图占位】、"式（n）"回改这类针对正文的替换都必须走这里：
    代码块/行内代码里的同样字样是字面文字，改了就是静默篡改，而且 verify 的
    正文比对两侧都剔代码区，查不出来。
    """
    return ''.join(chunk if is_code else fn(chunk)
                   for is_code, chunk in split_code(text))


def iter_noncode_lines(text):
    """逐行产出 (是否代码行, 行文本)。围栏行本身算代码行。

    行级扫描（标题归一化、分隔线消歧、编号分配）都用它跳过代码块：
    代码里的 `# 5 注释`、`---`、公式标记都只是字面文字。
    """
    # 对齐 split_code 的围栏、缩进代码和 HTML 注释保护范围。
    protected = []
    offset = 0
    for is_code, chunk in split_code(text):
        if is_code:
            protected.append((offset, offset + len(chunk)))
        offset += len(chunk)
    offset, index = 0, 0
    for ln in text.split('\n'):
        while index < len(protected) and protected[index][1] <= offset:
            index += 1
        yield (index < len(protected) and protected[index][0] <= offset
               and protected[index][1] >= offset + len(ln)), ln
        offset += len(ln) + 1


def separate_figures(text):
    """单行图占位自成一段。相邻图片是否成为带题注的独立插图也取决于这个边界。"""
    if '【图占位' not in text:
        return text
    return '\n'.join('\n' + line + '\n' if not code and re.fullmatch(r'【图占位[^】]*】[ \t]*', line)
                     else line for code, line in iter_noncode_lines(text))


def map_math(text, fn_block, fn_inline, fn_prose=None):
    """规整各类公式，跳过代码和注释。"""
    def on_plain(seg, offset):
        out, pos, citation = [], 0, False
        for m in MATH.finditer(seg):
            gap = seg[pos:m.start()]
            out.append(fn_prose(gap) if fn_prose else gap)
            pos = m.end()
            # 只延续上一条文献的语义，避免把 \[x\] \[2\] 的第二条公式变成引用。
            follows_citation = citation and re.fullmatch(r'[ \t]*[、，,；;~～–—-]?[ \t]*', gap)
            citation = False
            if m.group('inline') or m.group('paren'):
                out.append(fn_inline(m.group('inline') or compact_math(m.group('paren'))))
                # Pandoc 会把紧跟数字的结束 $ 当作普通文本。实体解码后仍是原数字。
                if m.group('paren') and pos < len(seg) and seg[pos].isdigit():
                    out.append('&#%d;' % ord(seg[pos]))
                    pos += 1
                continue
            body = m.group('display') or m.group('bracket') or m.group('equation')
            start = offset + m.start()
            prefix = text[text.rfind('\n', 0, start) + 1:start]
            # 正文中的文献\[1\] 是 Markdown 转义。独立成行的 \[1\] 仍是显示公式。
            if (m.group('bracket') and CITATION_NUMBERS.fullmatch(body)
                    and (follows_citation or re.search(r'[\w）)】](?:\*\*)?[ \t]*$', prefix))):
                citation = True
                out.append(m.group(0))
                continue
            quote = re.match(r'^(?:[ \t]*>[ \t]?)+', prefix)
            if quote:
                depth = quote.group(0).count('>')
                lines = body.split('\n')
                for i in range(1, len(lines)):
                    for _ in range(depth):
                        lines[i] = re.sub(r'^[ \t]*>[ \t]?', '', lines[i], count=1)
                body = '\n'.join(lines)
            out.append(fn_block(body))
        out.append(fn_prose(seg[pos:]) if fn_prose else seg[pos:])
        return ''.join(out)

    out, offset = [], 0
    for is_code, chunk in split_code(text):
        out.append(chunk if is_code else on_plain(chunk, offset))
        offset += len(chunk)
    return ''.join(out)


def compact_math(body):
    """保持数学语义地压成一行，避免破坏引用、列表和管道表格的容器语法。"""
    # 先去掉 TeX 行注释；不能让换行消失后 % 吞掉后续整条公式。
    body = strip_math_comments(body)
    return ' '.join(line.strip() for line in body.splitlines()).strip()


def strip_math_comments(body):
    return re.sub(r'(?<!\\)((?:\\\\)*)%[^\n]*', r'\1', body)


# ------------------------------------------------------- 1. 老式字体命令转换

FONT_CMDS = {'rm': 'mathrm', 'bf': 'mathbf', 'it': 'mathit',
             'sf': 'mathsf', 'tt': 'mathtt', 'cal': 'mathcal'}
# 先消费成对的反斜杠。\\rm 是换行后跟变量 rm，\\\rm 才包含字体命令。
FONT_RE = re.compile(r'\\\\|\\(' + '|'.join(FONT_CMDS) + r')(?![A-Za-z])')


def _match_brace(s, i):
    """s[i] == '{'，返回配对 '}' 的下标。"""
    depth = 0
    while i < len(s):
        if s[i] == '\\':
            i += 2
            continue
        if s[i] == '{':
            depth += 1
        elif s[i] == '}':
            depth -= 1
            if depth == 0:
                return i
        i += 1
    return -1


def fix_font_cmds(m, stats):
    """{\rm abc} -> {\mathrm{abc}}；\rm 作用到所在分组末尾，需要花括号配对。"""
    while True:
        hit = next((t for t in FONT_RE.finditer(m) if t.group(1)), None)
        if not hit:
            return m
        cmd = FONT_CMDS[hit.group(1)]
        # 向左跳过空白，看是否紧跟一个 '{'
        j = hit.start() - 1
        while j >= 0 and m[j] in ' \t\n':
            j -= 1
        if j >= 0 and m[j] == '{':
            close = _match_brace(m, j)
            if close == -1:
                # 括号不配对，保守处理：只换命令名，避免死循环
                m = m[:hit.start()] + '\\' + cmd + '{}' + m[hit.end():]
                stats['font_unbalanced'] += 1
                continue
            body = m[hit.end():close].strip()
            m = m[:j] + '{\\' + cmd + '{' + body + '}}' + m[close + 1:]
        else:
            # 裸 \rm：作用到当前片段末尾，取到下一个空白/结束
            tail = m[hit.end():]
            tok = re.match(r'\s*([A-Za-z0-9]+)', tail)
            if tok:
                m = m[:hit.start()] + '\\' + cmd + '{' + tok.group(1) + '}' + tail[tok.end():]
            else:
                m = m[:hit.start()] + m[hit.end():]
        stats['font_fixed'] += 1


# --------------------------------------------------------------- 2. \tag 提取

TAG_RE = re.compile(r'(?<!\\)((?:\\\\)*)\\tag\{([^}]*)\}')
LABEL_RE = re.compile(r'(?<!\\)((?:\\\\)*)\\label[ \t]*\{([^{}\n]+)\}')


def equation_labels(body):
    return [key.strip() for _, key in LABEL_RE.findall(body) if key.strip()]


def distinct_files(paths):
    """保持搜索顺序，重叠目录和指向同一文件的软、硬链接只算一次。"""
    distinct = {}
    for path in dict.fromkeys(paths):
        try:
            info = os.stat(path)
        except OSError:
            continue
        if stat.S_ISREG(info.st_mode):
            identity = (info.st_dev, info.st_ino) if info.st_ino else os.path.realpath(path)
            distinct.setdefault(identity, path)
    return list(distinct.values())


# ------------------------------------------------------------------ 主处理流程

def process(text, assets_dirs, stats, math_mode='omml', math_sink=None,
            number='all', number_style='plain', source_dir=None, number_captions=False):
    """math_mode:
         omml  —— 公式交给 pandoc 编译成 Word 原生公式对象（默认）
         latex —— 公式保留 LaTeX 源码，作为带样式的文本落到 docx 里，
                  再由 MathType / AxMath 的批量转换功能就地转成它们自己的公式对象。
                  好处是绕开 texmath 不支持的命令，
                  由更强的解析器处理；代价是必须装对应软件才能变成公式。
    """
    latex_mode = (math_mode == 'latex')
    equations = []

    # --- 2: 块公式里摘 \tag ---------------------------------
    def on_block(body):
        body = strip_math_comments(body)
        tags = [tag.strip() for _, tag in TAG_RE.findall(body)]
        labels = equation_labels(body)
        body = TAG_RE.sub(r'\1', body)
        body = LABEL_RE.sub(r'\1', body)
        # 块公式内部的空行会在 markdown 层断段，导致 pandoc 拿不到闭合的 $$，
        # 整个公式被静默吞掉（只剩两个孤立的 $$）。空行在 LaTeX 数学里无意义，直接压掉。
        # 先去掉首尾空白（摘掉 \tag 常留下尾部空行，那种无害），再统计真正危险的内部空行。
        body = body.strip()
        body, n = re.subn(r'\n[ \t]*\n+', '\n', body)
        if n:
            stats['blank_in_math'] += n
        body = fix_font_cmds(body, stats)
        body = body.strip()

        # 只在占位中携带索引，标签里的下划线等不应参与 Markdown 解析。
        marks = '⟦EQ:%d⟧' % len(equations)
        equations.append((tags[-1] if tags else '', labels))
        stats['tags'] += len(tags)

        stats['math_blocks'] += 1
        if latex_mode:
            # 用不含 markdown 特殊字符的令牌占位，避免 $ _ ^ * 被 pandoc 解析
            idx = len(math_sink)
            math_sink.append({'kind': 'display', 'tex': body})
            stats['math_latex'] += 1
            return '⟦MATHD:%d⟧' % idx + marks
        # 标记紧跟在 $$ 之后不空行 -> pandoc 会与公式合成同一段落
        return '$$' + compact_math(body) + '$$' + marks

    def on_inline(body):
        body = fix_font_cmds(body, stats)
        stats['math_inline'] += 1
        if latex_mode:
            idx = len(math_sink)
            math_sink.append({'kind': 'inline', 'tex': body.strip()})
            stats['math_latex'] += 1
            return '⟦MATHI:%d⟧' % idx
        return '$' + body + '$'

    text = separate_figures(map_math(text, on_block, on_inline))

    # --- 4: Obsidian wikilink 图片 --------------------------------------
    # 一次性建文件名索引：原实现每张图都全目录 os.walk，图多目录大时是 O(图x目录)
    img_index = {}
    directories = list(dict.fromkeys(os.path.abspath(d) for d in assets_dirs))
    for d in directories:
        if not os.path.isdir(d):
            stats['assets_bad'].append(d)
            continue
        for root, _dirs, files in os.walk(d):
            for f in files:
                img_index.setdefault(f, []).append(os.path.join(root, f))

    @lru_cache(maxsize=None)
    def resolve(name):
        # 源稿所在目录直接命中时无需搜索。指定子目录时不回退到同名文件。
        if source_dir or os.path.isabs(name):
            candidate = os.path.abspath(os.path.join(source_dir or '', name))
            if os.path.isfile(candidate):
                return candidate
        candidates = [os.path.abspath(os.path.join(d, name)) for d in directories]
        if '/' not in name and '\\' not in name:
            candidates.extend(img_index.get(name, ()))
        matches = distinct_files(candidates)
        if len(matches) > 1:
            stats.setdefault('img_ambiguous', {})[name] = matches
        return matches[0] if matches else None

    def on_wikiimg(m):
        name, _, size = m.group(1).partition('|')
        name = name.strip()
        path = resolve(name)
        if path:
            stats['img_found'] += 1
            # Pandoc 会解码 Markdown 实体和 URL。文件系统路径中的 %20、&amp; 等
            # 必须按字面编码一次，保留 Windows 盘符和路径分隔符。
            image = Path(path).absolute()
            url = quote(image.as_posix(), safe='/:')
            if image.suffix.lower() in ('.png', '.jpg', '.jpeg', '.gif'):
                hashes = stats.setdefault('image_hashes', {})
                if url not in hashes:
                    hashes[url] = hashlib.sha256(image.read_bytes()).hexdigest()
            # Obsidian 的数值单位是像素，非尺寸的别名沿用原来的处理方式。
            dimensions = re.fullmatch(r'([1-9][0-9]*)(?:\s*[xX×]\s*([1-9][0-9]*))?', size.strip())
            attrs = ''
            if dimensions:
                width, height = dimensions.groups()
                attrs = '{width=%spx%s}' % (width, ' height=%spx' % height if height else '')
            return '![](<%s>)%s' % (url, attrs)
        stats['img_missing'].append(name)
        # 纯 ASCII 令牌避免文件名被 Markdown 格式化，或在中西文交界处拆成多个 run。
        return '⟦MISSINGIMGX:%s⟧' % name.encode('utf-8').hex()

    text = map_noncode(text, lambda s: re.sub(r'!\[\[([^\]]+)\]\]', on_wikiimg, s))

    # --- 6: 图占位 ------------------------------------------------------
    def on_ph(m):
        stats['placeholders'] += 1
        return '⟦FIGPH⟧' + m.group(1) + '⟦ENDPH⟧'

    text = map_noncode(text, lambda s: re.sub(r'【(图占位[^】\n]*)】', on_ph, s))

    # --- 5/7: 标题层级归一化 + 分隔线消歧 --------------------------------
    fixed = []
    for in_code, ln in iter_noncode_lines(text):
        if in_code:
            fixed.append(ln)
            continue
        # Pandoc 把 OMML 公式拆成独立段。列表项以公式开头时先用一段临时
        # 文字承接真实的列表编号和层级，post.py 再将其移到公式段。
        if not latex_mode and '⟦EQ:' in ln:
            ln = re.sub(r'^((?:[ \t]*>)*[ \t]*(?:[-+*]|(?:\d+|[A-Za-z#])[.)]|\(\d+\))[ \t]+)(?=\$\$)',
                        r'\1⟦LISTEQ⟧', ln)
        # simple_tables/multiline_tables 已在入口禁用，保留 --- 的标题语义。
        h = re.match(r'^(#{1,6})\s+(.*)$', ln)
        if not h:
            fixed.append(ln)
            continue
        lvl, title = len(h.group(1)), h.group(2)
        # 按标题文字形态推断应有层级：# 章 / ## x.y / ### x.y.z / #### （n）
        if re.match(r'^[（(]\s*\d+\s*[)）]', title):
            want = 4
        elif re.match(r'^\d+\.\d+\.\d+', title):
            want = 3
        elif re.match(r'^\d+\.\d+', title) or re.match(r'^\d+\.\d+\s', title):
            want = 2
        elif re.match(r'^\d+\s*[、.]', title):
            want = 1
        else:
            want = lvl
        if want != lvl:
            stats['heading_fixed'].append('%s -> %s  %s' % ('#' * lvl, '#' * want, title[:40]))
            lvl = want
        fixed.append('#' * lvl + ' ' + title)
    text = '\n'.join(fixed)

    # --- 8: 公式编号分配 + 正文交叉引用回改 ------------------------------
    text = assign_numbers(text, stats, equations, number, number_style)
    if number_captions:
        import captions
        text = captions.prepare(text, stats)
    return text


# ------------------------------------------------- 8. 编号分配与交叉引用

EQ_MARK = re.compile(r'⟦EQ:(\d+)⟧')
H1_NUM = re.compile(r'^(?:(\d+)|第\s*(\d+|[一二三四五六七八九]?十[一二三四五六七八九]?'
                    r'|[零一二三四五六七八九])\s*章)')


def chapter_number(match):
    """兼容 # 2、# 第2章 和 # 第二章 等一级标题。"""
    value = match.group(1) or match.group(2)
    if value.isdigit():
        return value
    digits = '零一二三四五六七八九'
    tens, sep, ones = value.partition('十')
    if not sep:
        return str(digits.index(value))
    return str(10 * digits.index(tens or '一') + digits.index(ones or '零'))


def _heading_text(node):
    """保留标题文字和词间空格，忽略加粗等行内格式、链接地址和脚注内容。"""
    if isinstance(node, list):
        return ''.join(_heading_text(item) for item in node)
    if not isinstance(node, dict) or node.get('t') == 'Note':
        return ''
    if node.get('t') == 'Str':
        return node['c']
    if node.get('t') in ('Space', 'SoftBreak'):
        return ' '
    return _heading_text(node.get('c'))


def _equation_chapters(text):
    """按 Pandoc 识别的一级标题确定每个公式的章号，兼容 Setext 和带格式的标题。"""
    from md2docx import _pandoc_json, which_pandoc
    chapters, chapter = {}, None

    def visit(node):
        nonlocal chapter
        if isinstance(node, list):
            for item in node:
                visit(item)
        if not isinstance(node, dict):
            return
        kind, content = node.get('t'), node.get('c')
        if kind == 'Header' and content[0] == 1:
            match = H1_NUM.match(_heading_text(content[2]))
            if match:
                chapter = chapter_number(match)
        if kind == 'Str':
            for index in EQ_MARK.findall(content):
                chapters[index] = chapter
        else:
            visit(content)

    visit(_pandoc_json(which_pandoc(), text)['blocks'])
    return chapters


def _optional_bold(pattern):
    """公式编号可仅加粗数字，也可连括号一起加粗。标记须成对。"""
    return rf'(?:{pattern}|\*\*{pattern}\*\*|__{pattern}__)'


# 允许段内软换行，但不能跨空行把下一段的「（1）」接到上一段。
REF_SPACE = r'[^\S\n]*(?:\n[^\S\n]*)?'
# 「**图** 7」「**公式**（7）」的结束标记。优先让编号自己匹配成对的加粗标记。
REF_AFTER_NAME = r'(?:\*\*|__)??' + REF_SPACE
# 旧公式号可能按章分段（2-7、2.7）或带子式后缀（7a、2.7b）。按完整标签查表。
REF_ID = r'\d+(?:[.-]\d+)*[A-Za-z]?'
REF_NUMBER = r'[（(]' + REF_SPACE + _optional_bold(REF_ID) + REF_SPACE + r'[)）]'
REF_ITEM = _optional_bold(REF_NUMBER)
LINK_DEFINITION = re.compile(r'^ {0,3}\[(?!\^)([^\]\n]+)\]:[ \t]*\S+', re.M)
REF_LITERAL = (
    # 跳过数学、内部标记、显式书签、链接和图片。脚注定义「[^1]: ...」仍属于正文。
    r'(?P<literal>(?s:' + MATH.pattern + ')'
    + r'|⟦[^⟧]*⟧|\{#[^{}\n]+\}|\]\((?:[^()\n]|\([^()\n]*\))*\)|<https?://[^>\n]+>'
      r'|!?\[[^\]\n]*\]\[[^\]\n]*\]|!?\[[^\]\n]*(?=\]\()'
    + '|' + LINK_DEFINITION.pattern + r'|\[(?P<shortcut>[^\[\]\n]+)\])')
REF_RE = re.compile(
    REF_LITERAL
    + r'|(?<!\\)\\(?P<command>eqref|ref)[ \t]*\{(?P<key>[^{}\n]+)\}'
    # 保留「式」「公式」「等式」等引用，排除「方式」「模式」「形式」等普通用词。
    + r'|(?<![方模形样格范款仪])式' + REF_AFTER_NAME + REF_ITEM
    # 第一项也可能连同「式」一起加粗，如 **式（7）**、**（8）**。
    + r'(?:(?:\*\*|__)?' + REF_SPACE + r'[—–－\-至~～、，,和及与或]' + REF_SPACE + REF_ITEM + r')*',
    re.M)


def map_references(text, pattern, replace):
    """[图7] 有链接定义时保留原键，普通方括号内的文字照常更新。"""
    def normalize(key):
        return ' '.join(key.casefold().split())

    chunks = split_code(text)
    keys = {normalize(m[1]) for code, chunk in chunks if not code
            for m in LINK_DEFINITION.finditer(chunk)}

    def rewrite(m):
        key = m['shortcut']
        if key is not None and normalize(key) not in keys:
            return '[' + pattern.sub(replace, key) + ']'
        return replace(m)

    return ''.join(chunk if code else pattern.sub(rewrite, chunk) for code, chunk in chunks)


def assign_numbers(text, stats, equations, number='all', style='plain'):
    """给块公式分配最终编号，并把正文里的"式（旧号）"改写成指向新编号的引用标记。

    number: all=所有行间公式都编号 / tag=只给带 \tag 或 \label 的公式编号 / none=不编号
    style : plain=全文连续 (1)(2)... / chapter=按一级标题分章 (2-1)(3-1)...
    """
    tag2num = {}          # 旧 \tag 号 -> 新编号文本
    label2num = {}        # \label 与数字标签分开，允许两者同时出现

    def register(index, key, target, duplicates):
        if key in index:
            stats.setdefault(duplicates, []).append(key)
            target = None  # 有歧义时保留原文，不猜测目标
        index[key] = target

    seq_global = 0
    chapter_counts = Counter()
    chapters = _equation_chapters(text) if style == 'chapter' and equations and number != 'none' else {}
    out_lines = []

    for in_code, ln in iter_noncode_lines(text):
        if in_code:
            out_lines.append(ln)
            continue

        def on_mark(m):
            nonlocal seq_global
            origtag, labels = equations[int(m.group(1))]
            if number == 'none' or (number == 'tag' and not (origtag or labels)):
                return ''
            seq_global += 1
            chapter = chapters.get(m[1])
            if chapter:
                chapter_counts[chapter] += 1
                num = '%s-%d' % (chapter, chapter_counts[chapter])
            else:
                num = str(seq_global)
            bmk = 'eq_%d' % seq_global
            if origtag:
                register(tag2num, origtag, (num, bmk), 'dup_tags')
            for key in labels:
                register(label2num, key, (num, bmk), 'dup_labels')
            return '⟦EQNO:%s\\|%s\\|%d⟧' % (num, bmk, seq_global)

        out_lines.append(EQ_MARK.sub(on_mark, ln))

    text = '\n'.join(out_lines)
    stats['eq_numbered'] = seq_global

    # 正文交叉引用回改。只改能对上原 \tag 的，改不上的原样留下并报告，
    # 避免把作者本来就悬空的引用（比如某节公式在源文件里整节缺失）改错。
    def on_ref(m):
        if m.group('literal'):
            return m.group(0)
        if m.group('key'):
            key = m.group('key').strip()
            if key not in label2num:
                stats['ref_unresolved'].append(m.group())
            elif label2num[key]:
                num, bmk = label2num[key]
                stats['ref_remapped'] += 1
                # \ref 只显示编号，\eqref 带全角括号。
                kind = 'EQREFN' if m.group('command') == 'ref' else 'EQREF'
                return '⟦%s:%s\\|%s⟧' % (kind, bmk, num)
            return m.group()

        def replace_number(part):
            old = re.search(REF_ID, part[0])[0]
            if old in tag2num:
                if tag2num[old] is None:
                    return part.group(0)
                num, bmk = tag2num[old]
                stats['ref_remapped'] += 1
                # 仅数字加粗时，括号须留在加粗范围外。
                if re.search(r'[（(]' + REF_SPACE + r'(?:\*\*|__)', part[0]):
                    return '（**⟦EQREFN:%s\\|%s⟧**）' % (bmk, num)
                ref = '⟦EQREF:%s\\|%s⟧' % (bmk, num)
                return '**' + ref + '**' if '**' in part[0] or '__' in part[0] else ref
            stats['ref_unresolved'].append('式' + part.group(0))
            return part.group(0)
        return re.sub(REF_ITEM, replace_number, m.group(0))

    # 代码区里的"式（n）"是字面文字，不能改成 REF 域
    return map_references(text, REF_RE, on_ref)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('dst')
    ap.add_argument('--assets', nargs='*', default=[])
    ap.add_argument('--report')
    ap.add_argument('--number-captions', action='store_true')
    ap.add_argument('--math-mode', choices=['omml', 'latex'], default='omml',
                    help='omml=Word 原生公式(默认); latex=保留 LaTeX 源码待 MathType/AxMath 批量转换')
    ap.add_argument('--math-json', help='latex 模式下公式源码的落盘位置')
    ap.add_argument('--number', choices=['all', 'tag', 'none'], default='all',
                    help='all=所有行间公式右编号(默认); tag=只给带 \\tag 或 \\label 的公式编号; none=不编号')
    ap.add_argument('--number-style', choices=['plain', 'chapter'], default='plain',
                    help='plain=全文连续(1)(2)...; chapter=按章 (2-1)(3-1)...')
    a = ap.parse_args()
    _console_safe()

    stats = {'font_fixed': 0, 'font_unbalanced': 0, 'tags': 0,
             'img_found': 0, 'img_missing': [], 'placeholders': 0,
             'heading_fixed': [], 'hr_normalized': 0, 'math_latex': 0,
             'blank_in_math': 0, 'math_blocks': 0, 'math_inline': 0,
             'eq_numbered': 0, 'ref_remapped': 0, 'ref_unresolved': [],
             'dup_tags': [], 'assets_bad': []}
    math_sink = []
    # utf-8-sig：Windows 编辑器常写 BOM，留在文本里会让首个 '# 1、' 标题
    # 匹配不上行首正则——chapter 模式下第一章公式编号静默回退成全局序号
    text = open(a.src, encoding='utf-8-sig').read()
    out = process(text, a.assets, stats, a.math_mode, math_sink,
                  a.number, a.number_style, source_dir=os.path.dirname(os.path.abspath(a.src)),
                  number_captions=a.number_captions)
    open(a.dst, 'w', encoding='utf-8').write(out)

    if a.math_mode == 'latex':
        path = a.math_json or (a.dst + '.math.json')
        json.dump(math_sink, open(path, 'w', encoding='utf-8'), ensure_ascii=False)
        print('[pre] 公式模式 latex：保留 %d 个公式源码 -> %s'
              % (stats['math_latex'], os.path.basename(path)))

    print('[pre] 字体命令修正 %d 处（未配对 %d）' % (stats['font_fixed'], stats['font_unbalanced']))
    print('[pre] 行间公式编号 %d 个（源文件原有 \\tag %d 个，其余为新增）'
          % (stats['eq_numbered'], stats['tags']))
    print('[pre] 更新公式引用 %d 处' % stats['ref_remapped'])
    for warning in stats.get('caption_warnings', []):
        print('[pre] 注意：' + warning)
    if stats['ref_unresolved']:
        print('[pre] 注意：%d 处公式引用无对应编号，已原样保留：%s'
              % (len(stats['ref_unresolved']), '、'.join(stats['ref_unresolved'])))
    if stats['dup_tags']:
        print('[pre] 注意：源文件里重复的 \\tag 号 %s，相应引用保留原文' % '、'.join(stats['dup_tags']))
    if stats.get('dup_labels'):
        print('[pre] 注意：重复的 \\label %s，相应引用保留原文' % '、'.join(stats['dup_labels']))
    print('[pre] 图片解析成功 %d 张，缺失 %d 张 %s'
          % (stats['img_found'], len(stats['img_missing']), stats['img_missing'] or ''))
    for name, paths in stats.get('img_ambiguous', {}).items():
        print('[pre] 注意：图片 %s 匹配多个文件，请在原稿中指定路径。草稿选用 %s' % (name, paths[0]))
        print('[pre] 其他候选：' + '、'.join(paths[1:]))
    if stats['assets_bad']:
        print('[pre] 注意：已跳过不存在的 --assets 目录 %s'
              % '、'.join(stats['assets_bad']))
    print('[pre] 图占位 %d 处' % stats['placeholders'])
    print('[pre] 公式内空行压缩 %d 处（否则该公式会被 pandoc 整块吞掉）' % stats['blank_in_math'])
    print('[pre] 公式清点：块公式 %d 个，行内公式 %d 个，合计 %d'
          % (stats['math_blocks'], stats['math_inline'],
             stats['math_blocks'] + stats['math_inline']))
    if stats['heading_fixed']:
        print('[pre] 标题层级修正 %d 处：' % len(stats['heading_fixed']))
        for s in stats['heading_fixed']:
            print('       ' + s)
    if a.report:
        json.dump(stats, open(a.report, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)


if __name__ == '__main__':
    sys.exit(main())
