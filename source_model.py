"""用 Pandoc 的文档结构提取可见正文，避免把链接地址、代码或注释当成正文。"""
import re
from collections import Counter
from xml.etree import ElementTree as ET

import pre
from md2docx import parse_markdown

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'


def markdown_model(text, bibliography=None, csl=None, number='all', number_captions=False):
    model = {'block': 0, 'inline': 0, 'tag': 0, 'images': 0,
             'wiki_images': 0, 'ampersands': 0, 'links': 0, 'notes': 0, 'angles': [], 'scripts': []}
    labels = Counter()

    def display(body):
        value = pre.compact_math(body)
        labels.update(pre.equation_labels(value))
        return '$$' + value + '$$'

    text = pre.map_math(text, display, lambda s: '$' + s + '$')
    # 中文符号标签不是可见正文。缺失、重复或禁用编号时，成品仍应保留原文。
    if labels and number != 'none':
        def skip_resolved(m):
            return 'EQREF' if m['key'] and labels[m['key'].strip()] == 1 else m.group()
        text = pre.map_references(text, pre.REF_RE, skip_resolved)
    text = pre.separate_figures(text)
    if number_captions:
        import captions
        text = captions.separate_titles(text)

    def skip_wiki_image(match):
        model['wiki_images'] += 1
        # 保留段内位置，否则相邻的普通图片会被误认为独立插图，额外生成题注。
        return 'WIKIIMAGE'
    text = pre.map_noncode(text, lambda s: re.sub(r'!\[\[[^\]]*\]\]', skip_wiki_image, s))

    def visit(node, script=None):
        if isinstance(node, list):
            return ''.join(visit(v, script) for v in node)
        if not isinstance(node, dict):
            return ''
        kind, content = node.get('t'), node.get('c')
        if kind in ('Superscript', 'Subscript'):
            return visit(content, kind.lower())
        if kind == 'Str':
            if script:
                model['scripts'].extend((script, c) for c in content if not c.isspace())
            # 保留可见的尖括号文本，中文逐字比对无法发现其中的字母或数字丢失。
            model['angles'].extend(re.findall(r'<[^<>]+>', content))
            return content
        if kind in ('Code', 'CodeBlock', 'RawInline', 'RawBlock'):
            return ''
        if kind == 'Math':
            display = content[0]['t'] == 'DisplayMath'
            model['block' if display else 'inline'] += 1
            model['tag'] += int(display and bool(pre.TAG_RE.search(content[1]) or pre.equation_labels(content[1])))
            model['ampersands'] += len(re.findall(r'(?<!\\)(?:\\\\)*\\&', content[1]))
            return ''
        if kind == 'Image':
            model['images'] += 1
            return ''  # alt 属性不是正文；独立图片的题注位于 Figure/Caption 中。
        if kind == 'Link':
            model['links'] += 1
            return visit(content[1], script)
        if kind == 'Note':
            model['notes'] += 1
            return visit(content)
        return visit(content, script)

    model['text'] = visit(parse_markdown(text, bibliography, csl, quiet=True)['blocks'])
    return model


def docx_text(parts, scripts=None):
    """按正文阅读顺序展开脚注，忽略代码和公式；只读取可见的 w:t。"""
    notes = {}
    for filename, tag in (('word/footnotes.xml', 'footnote'),
                          ('word/endnotes.xml', 'endnote')):
        if filename in parts:
            for note in ET.fromstring(parts[filename]):
                notes[(tag, note.get(W + 'id'))] = note

    def visit(node, active=frozenset(), script=None):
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
            align = node.find(W + 'rPr/' + W + 'vertAlign')
            if align is not None:
                script = align.get(W + 'val')
        for tag in ('footnote', 'endnote'):
            if node.tag == W + tag + 'Reference':
                key = (tag, node.get(W + 'id'))
                return visit(notes[key], active | {key}) if key in notes and key not in active else ''
        if node.tag == W + 't':
            if scripts is not None and script in ('superscript', 'subscript'):
                scripts.extend((script, c) for c in node.text or '' if not c.isspace())
            return node.text or ''
        return ''.join(visit(child, active, script) for child in node)

    return visit(ET.fromstring(parts['word/document.xml']))
