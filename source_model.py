"""用 Pandoc 的文档结构提取可见正文，避免把链接地址、代码或注释当成正文。"""
import re
from xml.etree import ElementTree as ET

import pre
from md2docx import parse_markdown

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'


def markdown_model(text):
    model = {'block': 0, 'inline': 0, 'tag': 0, 'images': 0,
             'wiki_images': 0, 'ampersands': 0, 'links': 0, 'notes': 0, 'angles': []}
    # 只规整数学块的空行和容器前缀，不使用转换器的编号、字体或正文改写。
    text = pre.map_math(text, lambda s: '$$' + pre.compact_math(s) + '$$',
                        lambda s: '$' + s + '$')
    text = pre.separate_figures(text)

    def skip_wiki_image(match):
        model['wiki_images'] += 1
        # 保留段内位置，否则相邻的普通图片会被误认为独立插图，额外生成题注。
        return 'WIKIIMAGE'
    text = pre.map_noncode(text, lambda s: re.sub(r'!\[\[[^\]]*\]\]', skip_wiki_image, s))

    def visit(node):
        if isinstance(node, list):
            return ''.join(visit(v) for v in node)
        if not isinstance(node, dict):
            return ''
        kind, content = node.get('t'), node.get('c')
        if kind == 'Str':
            # 保留可见的尖括号文本，中文逐字比对无法发现其中的字母或数字丢失。
            model['angles'].extend(re.findall(r'<[^<>]+>', content))
            return content
        if kind in ('Code', 'CodeBlock', 'RawInline', 'RawBlock'):
            return ''
        if kind == 'Math':
            display = content[0]['t'] == 'DisplayMath'
            model['block' if display else 'inline'] += 1
            model['tag'] += int(display and bool(pre.TAG_RE.search(content[1])))
            model['ampersands'] += len(re.findall(r'(?<!\\)(?:\\\\)*\\&', content[1]))
            return ''
        if kind == 'Image':
            model['images'] += 1
            return ''  # alt 属性不是正文；独立图片的题注位于 Figure/Caption 中。
        if kind == 'Link':
            model['links'] += 1
            return visit(content[1])
        if kind == 'Note':
            model['notes'] += 1
        return visit(content)

    model['text'] = visit(parse_markdown(text)['blocks'])
    return model


def docx_text(parts):
    """按正文阅读顺序展开脚注，忽略代码和公式；只读取可见的 w:t。"""
    notes = {}
    for filename, tag in (('word/footnotes.xml', 'footnote'),
                          ('word/endnotes.xml', 'endnote')):
        if filename in parts:
            for note in ET.fromstring(parts[filename]):
                notes[(tag, note.get(W + 'id'))] = note

    def visit(node, active=frozenset()):
        if node.tag == M + 'oMath':
            return ''
        if node.tag == W + 'p':
            style = node.find(W + 'pPr/' + W + 'pStyle')
            if style is not None and style.get(W + 'val') == 'SourceCode':
                return ''
        if node.tag == W + 'r':
            style = node.find(W + 'rPr/' + W + 'rStyle')
            if style is not None and style.get(W + 'val') in ('VerbatimChar', 'MathSource'):
                return ''
        for tag in ('footnote', 'endnote'):
            if node.tag == W + tag + 'Reference':
                key = (tag, node.get(W + 'id'))
                return visit(notes[key], active | {key}) if key in notes and key not in active else ''
        if node.tag == W + 't':
            return node.text or ''
        return ''.join(visit(child, active) for child in node)

    return visit(ET.fromstring(parts['word/document.xml']))
