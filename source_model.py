"""用 Pandoc 的文档结构提取可见正文，避免把链接地址、代码或注释当成正文。"""
import re
from xml.etree import ElementTree as ET

import captions
import pre
from md2docx import parse_markdown

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
# 分隔单元格和脚注，不能把相邻单元格的 5 和 10 拼成 510。
CELL = '\x1f'
NOTE = '\x1e'
OBJECT = '\ufffc'  # 隔开被排除的内容，例如 5、公式和后面的英文单词。


def markdown_model(text, bibliography=None, csl=None, number='all', number_captions=False, source=None):
    model = {'block': 0, 'inline': 0, 'tag': 0, 'images': 0,
             'wiki_images': 0, 'ampersands': 0, 'links': 0, 'notes': 0, 'angles': [], 'scripts': []}
    # 从原稿独立建立书签与原编号的对应关系。只还原 Word 域，正文中恰好同值的数字仍须核对。
    original = model['equation_tags'] = {}
    labels = {}

    def display(body):
        value = pre.compact_math(body)
        keys = pre.equation_labels(value)
        tags = pre.TAG_RE.findall(value)
        if number == 'all' or (number == 'tag' and (tags or keys)):
            tag = tags[-1][1].strip() if tags else ''
            old = tag if re.fullmatch(pre.REF_ID, tag) else 'EQREF'
            original['eq_%d' % (len(original) + 1)] = old
            for key in keys:
                labels[key] = None if key in labels else old
        return '$$' + value + '$$'

    text = pre.map_math(text, display, lambda s: '$' + s + '$')
    # 中文符号标签不是可见正文。缺失、重复或禁用编号时，成品仍应保留原文。
    if labels:
        def skip_resolved(m):
            old = m['key'] and labels.get(m['key'].strip())
            if not old:
                return m.group()
            # 避免行首的 \ref{...}. 被重新解析成编号列表，或与相邻数字连写。
            return OBJECT + old + OBJECT
        text = pre.map_references(text, pre.REF_RE, skip_resolved)
    text = pre.separate_figures(text)
    if number_captions:
        # 从原稿算出允许变化的图表数字，不能凭成品中的 REF 域认定一处改写是合法的。
        text = captions.prepare(text, {})

    def skip_wiki_image(match):
        model['wiki_images'] += 1
        # 保留段内位置，否则相邻的普通图片会被误认为独立插图，额外生成题注。
        return OBJECT
    text = pre.map_noncode(text, lambda s: re.sub(r'!\[\[[^\]]*\]\]', skip_wiki_image, s))

    def visit(node, script=None):
        if isinstance(node, list):
            text = ''.join(visit(v, script) for v in node)
            # Pandoc Cell = [属性, 对齐, 跨行数, 跨列数, 块列表]。
            if len(node) == 5 and isinstance(node[2], int) and isinstance(node[3], int):
                return CELL + text + CELL
            return text
        if not isinstance(node, dict):
            return ''
        kind, content = node.get('t'), node.get('c')
        if kind in ('Space', 'SoftBreak'):
            return ' '
        if kind == 'LineBreak':
            return '\n'
        if kind in ('Para', 'Plain', 'Header'):
            return visit(content, script) + '\n'
        if kind in ('Superscript', 'Subscript'):
            return visit(content, kind.lower())
        if kind == 'Str':
            if number_captions:
                content = captions.TOKEN.sub(r'\3', content)
            if script:
                model['scripts'].extend((script, c) for c in content if not c.isspace())
            # 保留可见的尖括号文本，中文逐字比对无法发现其中的字母或数字丢失。
            model['angles'].extend(re.findall(r'<[^<>]+>', content))
            return content
        if kind in ('Code', 'CodeBlock'):
            return OBJECT
        if kind in ('RawInline', 'RawBlock'):
            return ''
        if kind == 'Math':
            display = content[0]['t'] == 'DisplayMath'
            model['block' if display else 'inline'] += 1
            model['tag'] += int(display and bool(pre.TAG_RE.search(content[1]) or pre.equation_labels(content[1])))
            model['ampersands'] += len(re.findall(r'(?<!\\)(?:\\\\)*\\&', content[1]))
            return OBJECT
        if kind == 'Image':
            model['images'] += 1
            return OBJECT  # alt 属性不是正文；独立图片的题注位于 Figure/Caption 中。
        if kind == 'Link':
            model['links'] += 1
            return visit(content[1], script)
        if kind == 'Note':
            model['notes'] += 1
            return NOTE + visit(content) + NOTE
        return visit(content, script)

    model['text'] = visit(parse_markdown(text, bibliography, csl, quiet=True, source=source)['blocks'])
    return model


def docx_text(parts, scripts=None, equation_tags=None):
    """按阅读顺序展开脚注。自动编号和引用的实际域值另由 verify 检查。"""
    notes = {}
    for filename, tag in (('word/footnotes.xml', 'footnote'),
                          ('word/endnotes.xml', 'endnote')):
        if filename in parts:
            for note in ET.fromstring(parts[filename]):
                notes[(tag, note.get(W + 'id'))] = note

    def visit(node, active=frozenset(), script=None):
        if node.tag in (M + 'oMath', W + 'drawing'):
            return OBJECT
        if node.tag == W + 'tab':
            return ' '
        if node.tag == W + 'br':
            return '\n'
        if equation_tags and node.tag == W + 'fldSimple':
            command = node.get(W + 'instr', '').split()
            if len(command) >= 2 and command[0] == 'REF' and command[1] in equation_tags:
                return OBJECT + equation_tags[command[1]] + OBJECT
        if node.tag == W + 'p':
            style = node.find(W + 'pPr/' + W + 'pStyle')
            if style is not None and style.get(W + 'val') == 'SourceCode':
                return OBJECT
        if node.tag == W + 'r':
            style = node.find(W + 'rPr/' + W + 'rStyle')
            if style is not None and style.get(W + 'val') in ('VerbatimChar', 'MathSource'):
                return OBJECT
            align = node.find(W + 'rPr/' + W + 'vertAlign')
            if align is not None:
                script = align.get(W + 'val')
        for tag in ('footnote', 'endnote'):
            if node.tag == W + tag + 'Reference':
                key = (tag, node.get(W + 'id'))
                if key in notes and key not in active:
                    return NOTE + visit(notes[key], active | {key}) + NOTE
                return ''
        if node.tag == W + 't':
            if scripts is not None and script in ('superscript', 'subscript'):
                scripts.extend((script, c) for c in node.text or '' if not c.isspace())
            return node.text or ''
        text = ''.join(visit(child, active, script) for child in node)
        if node.tag == W + 'tc':
            return CELL + text + CELL
        if node.tag == W + 'p':
            if style is not None and style.get(W + 'val') == 'EquationNumbered':
                text = re.sub(r'（\d+(?:-\d+)?）\s*$', '', text)
            return text + '\n'
        return text

    return visit(ET.fromstring(parts['word/document.xml']))
