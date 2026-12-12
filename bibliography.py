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


def apply_bibliography(document, pandoc, bibliography, csl=None, strict=False, quiet=False):
    """处理已解析的文档，避免二次解析 Markdown 改动公式、链接或内部标记。"""
    cmd = [pandoc, '--from', 'json', '--to', 'json', '--citeproc']
    for option, path in (('--bibliography', bibliography), ('--csl', csl)):
        if path is not None:
            if not Path(path).is_file():
                raise ValueError('%s 找不到文件：%s' % (option, path))
            cmd.extend([option, str(Path(path).absolute())])
    # 原稿以标题结尾时，citeproc 会直接复用它，避免重复生成“参考文献”。
    if document['blocks'] and document['blocks'][-1]['t'] != 'Header':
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
