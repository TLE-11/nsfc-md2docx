"""让 Pandoc citeproc 在写出 DOCX 前统一处理 Markdown 和 LaTeX 引用。"""
import json
from pathlib import Path
import re
import subprocess
import sys


def tex_citation(value):
    r"""只转换真实的 RawInline \cite{key1,key2}，保留转义文字和其他命令。"""
    match = re.fullmatch(r'\\cite\s*\{\s*([^\s,{}]+(?:\s*,\s*[^\s,{}]+)*)\s*\}', value)
    if not match:
        return None
    # 与 Pandoc LaTeX reader 产生的 Cite 一致，多个键属于同一组引用。
    citations = [{'citationId': key.strip(), 'citationPrefix': [], 'citationSuffix': [],
                  'citationMode': {'t': 'NormalCitation'}, 'citationNoteNum': 0, 'citationHash': 0}
                 for key in match[1].split(',')]
    return {'t': 'Cite', 'c': [citations, [{'t': 'Str', 'c': value}]]}


def _citations(node):
    """只取 Pandoc 已识别的真实引用，跳过代码、注释和未引用的文献。"""
    if isinstance(node, list):
        for item in node:
            yield from _citations(item)
    elif isinstance(node, dict):
        if node.get('t') == 'Cite':
            yield from node['c'][0]
        yield from _citations(node.get('c'))


def _conflicting_keys(pandoc, bibliography, cited):
    # citeproc 遇到同键文献可能静默覆盖。先用同一解析器取出全部条目，
    # 让 Pandoc 处理 BibTeX 注释、宏和嵌套花括号，按原始大小写匹配键。
    path = Path(bibliography).absolute()
    reader = {'.bib': 'biblatex', '.biblatex': 'biblatex', '.bibtex': 'bibtex',
              '.json': 'csljson', '.csljson': 'csljson', '.ris': 'ris'}.get(path.suffix.lower())
    if not reader or not cited:
        return []
    result = subprocess.run([pandoc, '--from', reader, '--to', 'csljson', str(path)],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    if result.returncode:
        raise ValueError('参考文献处理失败：' + result.stderr.decode('utf-8', errors='replace').strip())
    seen, conflicts = {}, set()
    for entry in json.loads(result.stdout):
        key = entry.get('id')
        if key in cited and seen.setdefault(key, entry) != entry:
            conflicts.add(key)
    return sorted(conflicts)


def _comment_only(block):
    # 缩进的 HTML 注释也可能被解析为仅含 RawInline 的段落。
    nodes = block['c'] if block['t'] == 'Para' else [block]
    return all(n['t'] in ('Space', 'SoftBreak') or
               (n['t'] in ('RawBlock', 'RawInline') and n['c'][0] == 'html'
                and n['c'][1].strip().startswith('<!--')) for n in nodes)


def apply_bibliography(document, pandoc, bibliography, csl=None, strict=False, quiet=False):
    """处理已解析的文档，避免二次解析 Markdown 改动公式、链接或内部标记。"""
    cmd = [pandoc, '--from', 'json', '--to', 'json', '--citeproc']
    for option, path in (('--bibliography', bibliography), ('--csl', csl)):
        if path is not None:
            if not Path(path).is_file():
                raise ValueError('%s 找不到文件：%s' % (option, path))
            cmd.extend([option, str(Path(path).absolute())])
    if not quiet:
        citations = list(_citations(document['blocks']))
        # [@a，@b] 会把 @b 当成 @a 的后缀，citeproc 可能只显示后者。
        # 合法页码后缀不是 Cite，英文分号和 \cite{a,b} 则生成并列条目。
        nested = sorted({'@' + c['citationId'] for c in citations
                         if any(n['t'] == 'Cite' for n in c['citationSuffix'])})
        warnings = []
        if nested:
            warnings.append('文献引用可能遗漏，请用英文分号分隔同组引文，如 [@a; @b]，请检查：' + '、'.join(nested))
        conflicts = _conflicting_keys(pandoc, bibliography, {c['citationId'] for c in citations})
        if conflicts:
            warnings.append('文献键重复且对应不同条目：' + '、'.join(conflicts))
        for warning in warnings:
            if strict:
                raise ValueError(warning)
            print('[pipe] 注意：%s' % warning, file=sys.stderr)
    # 去掉末尾独占段落的注释，以免重复生成文献标题或在书目前留下空段。
    blocks = document['blocks'].copy()
    while blocks and _comment_only(blocks[-1]):
        blocks.pop()
    document = dict(document, blocks=blocks)
    if blocks and blocks[-1]['t'] != 'Header':
        cmd.extend(['--metadata', 'reference-section-title=参考文献'])
    if strict:
        cmd.append('--fail-if-warnings')
    result = subprocess.run(cmd, input=json.dumps(document, ensure_ascii=False).encode('utf-8'),
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    message = result.stderr.decode('utf-8', errors='replace').strip()
    if result.returncode:
        raise ValueError('参考文献处理失败：%s' % (message or 'Pandoc 退出码 %d' % result.returncode))
    if message and not quiet:
        print(message, file=sys.stderr)
    return json.loads(result.stdout)


def capture_bibliography_math(document, math_json):
    """LaTeX 模式的正文已由 pre.py 占位。把 citeproc 新增的公式接到同一份源码清单。"""
    path = Path(math_json)
    formulas = json.loads(path.read_text(encoding='utf-8'))
    original = len(formulas)

    def visit(node):
        if isinstance(node, list):
            for child in node:
                visit(child)
        elif isinstance(node, dict):
            if node.get('t') == 'Math':
                kind, tex = node['c']
                if kind['t'] == 'DisplayMath':
                    raise ValueError('参考文献含行间公式，请在文献库中改用 $...$ 行内公式')
                node.update(t='Str', c='⟦MATHI:%d⟧' % len(formulas))
                formulas.append({'kind': 'inline', 'tex': tex})
            else:
                visit(node.get('c'))

    visit(document['blocks'])
    if len(formulas) != original:
        path.write_text(json.dumps(formulas, ensure_ascii=False), encoding='utf-8')
