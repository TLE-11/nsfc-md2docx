#!/usr/bin/env python3
"""Markdown -> Word（中文本子排版）一键流水线。跨平台，Windows / macOS / Linux 通用。

  python md2docx.py 输入.md [-o 输出.docx] [选项]

只依赖 Python 3 标准库 + pandoc 可执行文件。Windows 上不需要 bash / WSL。

主要选项：
  --math-mode omml|latex   公式形态。omml=Word 原生公式（默认，不需插件）；
                           latex=保留 LaTeX 源码，交给 MathType/AxMath 批量转换
  --number all|tag|none    行间公式右编号范围。默认 all（所有行间公式都编号）
  --number-style plain|chapter   (1)(2)... 还是 (2-1)(3-1)...
  --fonts windows|macos    样式模板字体档位。windows=宋体/黑体（出稿用）；
                           macos=Songti SC/Heiti SC（本机预览用，macOS 没有宋体）
  --assets 目录 ...        图片附件搜索目录（Obsidian 附件目录）
  --strict                 交稿前拒绝缺图、图占位、未解决的引用等问题
  --number-captions        图、表分别自动编号并更新正文引用
  --bibliography FILE      使用 Pandoc citeproc 生成参考文献，可同时指定 --csl FILE
  --template FILE          将正文插入指定 Word 模板的 {{正文}} 段落
  --pdf                    额外用 LibreOffice 渲染一份 PDF 便于肉眼检查
  --keep-temp              保留中间文件，便于排查
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = os.path.dirname(os.path.abspath(__file__))

# pandoc 扩展说明：
#   +tex_math_dollars       $...$ / $$...$$ 识别为公式
#   -yaml_metadata_block    否则文中的 --- 被误判成 YAML 头，直接报错退出
#   -simple_tables
#   -multiline_tables       否则 --- 被当成表格头分隔符，把后面整段正文吞成表格纯文本
PANDOC_FROM = ('markdown+tex_math_dollars-yaml_metadata_block'
               '-simple_tables-multiline_tables')

# Pandoc 可能把两个不等式之间的文字解析成无属性值的 HTML 标签。
# 限定为两个操作数和连接词，不展开真实标签、带属性的标记或注释。
COMPARISON = re.compile(
    r'<[\w.]+(?:\s+(?:and|or|then|[\u4e00-\u9fff]+)\s+|\s*[\u4e00-\u9fff]\s*)[\w.]+>',
    re.I)


def which_pandoc():
    p = shutil.which('pandoc')
    if p:
        return p
    # Windows 常见安装位置（装完没重启终端时 PATH 里可能还没有）
    for c in (os.path.expandvars(r'%LOCALAPPDATA%\Pandoc\pandoc.exe'),
              r'C:\Program Files\Pandoc\pandoc.exe'):
        if os.path.exists(c):
            return c
    sys.exit('找不到 pandoc。装法：\n'
             '  Windows : winget install --id JohnMacFarlane.Pandoc\n'
             '            或 choco install pandoc\n'
             '  macOS   : brew install pandoc\n'
             '  Linux   : apt install pandoc')


def which_soffice():
    for c in ('soffice', 'libreoffice'):
        p = shutil.which(c)
        if p:
            return p
    for c in ('/Applications/LibreOffice.app/Contents/MacOS/soffice',
              r'C:\Program Files\LibreOffice\program\soffice.exe'):
        if os.path.exists(c):
            return c
    return None


def parse_markdown(text, bibliography=None, csl=None, strict=False, quiet=False):
    """让 Pandoc 先展开数学宏，再保留 DOCX 写出时会被丢弃的正文。"""
    def keep_text(node):
        if strict and not bibliography and node.get('t') == 'Cite':
            sys.exit('[strict] 检测到文献引用，请指定 --bibliography')
        if node.get('t') not in ('RawInline', 'RawBlock'):
            return node
        fmt, value = node['c']
        if fmt in ('tex', 'latex'):
            if (bibliography or strict) and node['t'] == 'RawInline':
                from bibliography import tex_citation
                citation = tex_citation(value)
                if citation:
                    if not bibliography:
                        sys.exit('[strict] 检测到文献引用，请指定 --bibliography')
                    return citation
            # 宏定义本身不属于正文。禁用 raw_tex 会连带禁用公式中的宏展开。
            if re.match(r'\\(?:(?:re)?newcommand|providecommand|def|DeclareMathOperator)\b', value):
                return node
        elif fmt == 'html':
            if not COMPARISON.fullmatch(value):
                return node
        else:
            return node
        literal = {'t': 'Str', 'c': value}
        return literal if node['t'] == 'RawInline' else {'t': 'Para', 'c': [literal]}

    pandoc = which_pandoc()
    result = subprocess.run([pandoc, '--from', PANDOC_FROM, '--to', 'json'],
                            input=text.encode('utf-8'), stdout=subprocess.PIPE)
    if result.returncode:
        sys.exit('[pipe] pandoc 解析 Markdown 失败（退出码 %d）' % result.returncode)
    document = json.loads(result.stdout, object_hook=keep_text)
    if bibliography:
        from bibliography import apply_bibliography
        try:
            document = apply_bibliography(document, pandoc, bibliography, csl, strict, quiet)
        except ValueError as error:
            sys.exit('[pipe] %s' % error)
    return document


def run(cmd, label, data=None):
    r = subprocess.run(cmd, input=data)
    if r.returncode != 0:
        sys.exit('[pipe] %s 失败（退出码 %d）' % (label, r.returncode))


def check_output_paths(src, ref, out, pdf, bibliography=None, csl=None):
    """在写入前检查所有输出，兼顾相对路径、软链接和已有文件的硬链接。"""
    protected = {'输入文件': Path(src), '样式模板': Path(ref)}
    if bibliography:
        protected['文献库'] = Path(bibliography)
    if csl:
        protected['引文样式'] = Path(csl)
    outputs = {'DOCX': Path(out)}
    if pdf:
        # 不区分大小写的文件系统上，尚未创建的 .PDF 和 .pdf 也会相互覆盖。
        if Path(out).suffix.casefold() == '.pdf':
            sys.exit('[pipe] 路径冲突，DOCX 与 PDF 输出同名，请用 -o 指定 .docx 文件')
        outputs['PDF'] = Path(out).with_suffix('.pdf')
    for kind, target in outputs.items():
        for label, path in protected.items():
            if (target.resolve() == path.resolve()
                    or (target.exists() and path.exists() and target.samefile(path))):
                sys.exit('[pipe] 路径冲突，%s 输出与%s相同，请用 -o 另选输出文件：%s'
                         % (kind, label, target))
        protected[kind] = target


def submission_issues(stats):
    """按预处理时实际遇到的问题汇总，核对原稿不依赖成品中的提示文字。"""
    checks = [('img_missing', '缺图'), ('img_ambiguous', '同名图片'), ('placeholders', '图占位'),
              ('ref_unresolved', '未解析的公式引用'), ('dup_tags', '重复公式编号'),
              ('dup_labels', '重复公式标签'), ('caption_warnings', '图表编号或引用问题')]
    issues = []
    for key, label in checks:
        value = stats.get(key)
        if value:
            count = value if isinstance(value, int) else len(value)
            issues.append('%s %d 处' % (label, count))
    return issues


def export_pdf(soffice, docx):
    """只发布本次成功导出的 PDF，失败时保留旧预览但不把它报告为新结果。"""
    docx = Path(docx).resolve()
    with tempfile.TemporaryDirectory(prefix='.md2docx-pdf-', dir=docx.parent) as temp:
        folder = Path(temp)
        result = subprocess.run([
            soffice, '-env:UserInstallation=' + (folder / 'profile').as_uri(),
            '--headless', '--convert-to', 'pdf', str(docx), '--outdir', str(folder)],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        generated = folder / (docx.stem + '.pdf')
        if result.returncode != 0 or not generated.is_file() or generated.stat().st_size == 0:
            return None
        target = docx.with_suffix('.pdf')
        os.replace(generated, target)
        return str(target)


def _console_safe():
    """Windows GBK 控制台打印 GBK 之外的字符会 UnicodeEncodeError，掩盖真实报错。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors='replace')
        except Exception:
            pass


def main():
    _console_safe()
    ap = argparse.ArgumentParser(add_help=True)
    ap.add_argument('src')
    ap.add_argument('-o', '--out')
    ap.add_argument('--math-mode', choices=['omml', 'latex'], default='omml')
    ap.add_argument('--number', choices=['all', 'tag', 'none'], default='all',
                    help=r'all 给全部行间公式编号，tag 只编号带 \tag 或 \label 的公式，none 不编号')
    ap.add_argument('--number-style', choices=['plain', 'chapter'], default='plain')
    ap.add_argument('--fonts', choices=['windows', 'macos'], default='windows')
    ap.add_argument('--assets', nargs='*', default=[])
    templates = ap.add_mutually_exclusive_group()
    templates.add_argument('--reference', help='只使用指定 DOCX 的样式和版式')
    templates.add_argument('--template', help='把文稿插入 DOCX 模板的 {{正文}} 独立段落')
    ap.add_argument('--strict', action='store_true', help='交稿检查，缺图、图占位或引用未解决时停止')
    ap.add_argument('--number-captions', action='store_true', help='图、表自动编号并更新正文引用')
    ap.add_argument('--bibliography', help='文献库文件，例如 refs.bib')
    ap.add_argument('--csl', help='与 --bibliography 配合使用的 CSL 引文样式文件')
    ap.add_argument('--pdf', action='store_true')
    ap.add_argument('--keep-temp', action='store_true')
    a = ap.parse_args()

    if a.csl and not a.bibliography:
        ap.error('--csl 需要同时指定 --bibliography')
    for path in (a.src, a.reference, a.template, a.bibliography, a.csl):
        if path is not None and not os.path.isfile(path):
            sys.exit('找不到输入文件: %s' % path)
    out = a.out or (os.path.splitext(a.src)[0] + '.docx')
    ref = a.template or a.reference or os.path.join(HERE, 'reference-v2-%s.docx' % a.fonts)
    check_output_paths(a.src, ref, out, a.pdf, a.bibliography, a.csl)
    # -o 指向不存在的目录时自动创建，否则要到 post.py 落盘才报一串 traceback
    out_dir = os.path.dirname(os.path.abspath(out))
    if not os.path.isdir(out_dir):
        os.makedirs(out_dir, exist_ok=True)
    pandoc = which_pandoc()
    py = sys.executable

    if not os.path.exists(ref):
        print('[pipe] 生成样式模板（字体档位: %s）' % a.fonts)
        run([py, os.path.join(HERE, 'make_reference.py'), ref,
             '--font-profile', a.fonts], 'make_reference')

    tmp = tempfile.mkdtemp(prefix='md2docx_')
    # 与目标同一文件系统；所有验证通过后才替换成品。
    candidate = None
    try:
        fd, candidate = tempfile.mkstemp(prefix='.md2docx-', suffix='.docx', dir=out_dir)
        os.close(fd)
        pre_md = os.path.join(tmp, 'pre.md')
        report = os.path.join(tmp, 'pre.json')
        math_json = os.path.join(tmp, 'math.json')
        step1 = os.path.join(tmp, 'step1.docx')
        captions = ['--number-captions'] if a.number_captions else []

        print('[pipe] 1/4 预处理（公式 %s，编号 %s/%s）'
              % (a.math_mode, a.number, a.number_style))
        cmd = [py, os.path.join(HERE, 'pre.py'), a.src, pre_md,
               '--math-mode', a.math_mode, '--math-json', math_json, '--report', report,
               '--number', a.number, '--number-style', a.number_style] + captions
        if a.assets:
            cmd += ['--assets'] + a.assets
        run(cmd, 'pre.py')
        issues = submission_issues(json.loads(Path(report).read_text(encoding='utf-8')))
        if a.strict and issues:
            sys.exit('[strict] 交稿检查未通过，' + '，'.join(issues))

        print('[pipe] 2/4 pandoc 转换')
        rp = [os.path.dirname(os.path.abspath(a.src))] + list(a.assets)
        document = parse_markdown(Path(pre_md).read_text(encoding='utf-8'),
                                  a.bibliography, a.csl, a.strict)
        if a.math_mode == 'latex' and a.bibliography:
            from bibliography import capture_bibliography_math
            try:
                capture_bibliography_math(document, math_json)
            except ValueError as error:
                sys.exit('[pipe] %s' % error)
        run([pandoc, '--from', 'json', '--to', 'docx',
             '--reference-doc', ref, '--resource-path', os.pathsep.join(rp),
             '-o', step1], 'pandoc', json.dumps(document, ensure_ascii=False).encode('utf-8'))
        if not os.path.exists(step1):
            sys.exit('[pipe] pandoc 没有产出文件')

        print('[pipe] 3/4 后处理')
        run([py, os.path.join(HERE, 'post.py'), step1, candidate,
             '--math-json', math_json, '--number-style', a.number_style,
             '--font-profile', a.fonts] + captions, 'post.py')

        print('[pipe] 4/4 校验')
        verify = [py, os.path.join(HERE, 'verify.py'), a.src, candidate,
                  '--math-mode', a.math_mode, '--number', a.number,
                  '--prepared-md', pre_md, '--pre-report', report] + captions
        if a.strict:
            verify.append('--strict')
        if a.bibliography:
            verify += ['--bibliography', a.bibliography]
        if a.csl:
            verify += ['--csl', a.csl]
        r = subprocess.run(verify)
        if r.returncode != 0:
            sys.exit('[pipe] 校验未通过，产物可能有问题，请看上面的失败项')
        if a.template:
            from template_fill import fill_template
            try:
                fill_template(a.template, candidate)
            except ValueError as error:
                sys.exit('[pipe] 模板填充失败，%s' % error)
        os.replace(candidate, out)
    finally:
        if candidate and os.path.exists(candidate):
            os.remove(candidate)
        if a.keep_temp:
            print('[pipe] 中间文件保留在 %s' % tmp)
        else:
            shutil.rmtree(tmp, ignore_errors=True)

    print('[pipe] 完成 -> %s' % out)
    if issues:
        print('[pipe] 交稿前仍需处理：' + '，'.join(issues))

    if a.pdf:
        so = which_soffice()
        if not so:
            print('[pipe] 未找到 LibreOffice，跳过 PDF 预览')
        else:
            pdf = export_pdf(so, out)
            if pdf:
                print('[pipe] PDF 预览 -> %s' % pdf)
            else:
                print('[pipe] 注意：本次 PDF 导出失败；已有 PDF 未更新')

    if a.math_mode == 'latex':
        print("""
[pipe] 公式现在是蓝色等宽的 LaTeX 源码，需在 Windows + MS Word 上做最后一步：
       1. 打开 docx，按 Alt+F11 进 VBA 编辑器
       2. 文件 -> 导入文件，选 mathtype_axmath.bas（仓库根目录）
       3. 运行 ConvertLatexToMathType 或 ConvertLatexToAxMath
       详见 README_cn.md 的「支持 MathType / AxMath」一节""")


if __name__ == '__main__':
    main()
