"""把已校验的正文插回作为 Pandoc reference 的 DOCX 模板。"""
import os
from pathlib import Path
import re
import tempfile
from xml.dom import XMLNS_NAMESPACE, minidom
from xml.parsers.expat import ExpatError
from zipfile import BadZipFile, ZipFile

from equation_layout import section_height, section_width


W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
DC = 'http://purl.org/dc/elements/1.1/'
CORE = 'docProps/core.xml'
CORE_FIELDS = {'TITLE': 'title', 'SUBJECT': 'subject', 'AUTHOR': 'creator'}
PROPERTY_FIELD = re.compile(r'^\s*(?:(?:DOCPROPERTY|INFO)\s+)?("?)(\w+)\1(?=\s|\\|$)', re.I)
DOCUMENT = 'word/document.xml'
RELS = 'word/_rels/document.xml.rels'
NUMBERING = 'word/numbering.xml'
MARKER = '{{正文}}'


def _word(node, name):
    return node.getElementsByTagNameNS(W, name)


def _marker(body):
    matches = []
    for p in _word(body, 'p'):
        text = ''.join(n.data for t in _word(p, 't') for n in t.childNodes if n.nodeType == n.TEXT_NODE)
        if MARKER in text:
            if p.parentNode is not body or text.strip() != MARKER:
                raise ValueError('模板的 {{正文}} 需单独占一段，放在表格和文本框之外')
            matches.append(p)
    if len(matches) != 1:
        raise ValueError('模板应包含唯一一个独占段落的 {{正文}} 标记')
    p = matches[0]
    # 只允许标记本身和排版属性；仅检查 w:t 会把同段的公式、图片等一起删除。
    allowed = ('pPr', 'r', 'rPr', 't', 'proofErr', 'lastRenderedPageBreak')
    if _word(p, 'sectPr') or any(
            n.namespaceURI != W or n.localName not in allowed
            for parent in [p] + _word(p, 'r') for n in parent.childNodes if n.nodeType == n.ELEMENT_NODE):
        raise ValueError('请将 {{正文}} 放在不含其他内容或分节符的独立段落')
    return p


def _namespaces(dst, src):
    # Word 的 mc:Ignorable 也会按字面引用前缀，不能让 XML 序列化器重命名。
    for attr in src.documentElement.attributes.values():
        if attr.namespaceURI == XMLNS_NAMESPACE:
            root = dst.documentElement
            if root.hasAttribute(attr.name) and root.getAttribute(attr.name) != attr.value:
                raise ValueError('模板与正文的命名空间冲突：' + attr.name)
            root.setAttributeNS(XMLNS_NAMESPACE, attr.name, attr.value)


def _relationships(template, candidate, body):
    """Pandoc 沿用模板图片和页眉页脚，但会移除模板正文超链接，并重新分配关系 ID。"""
    src = minidom.parseString(template.read(RELS))
    dst = minidom.parseString(candidate.read(RELS))
    old = {n.getAttribute('Id'): n for n in src.getElementsByTagNameNS('*', 'Relationship')}
    current = {n.getAttribute('Id'): n for n in dst.getElementsByTagNameNS('*', 'Relationship')}

    def key(rel):
        return tuple(rel.getAttribute(k) for k in ('Type', 'Target', 'TargetMode'))

    lookup = {key(n): i for i, n in current.items()}
    files = set(candidate.namelist())
    headers_and_footers = set()
    for node in body.getElementsByTagName('*'):
        for attr in node.attributes.values():
            if attr.namespaceURI != R:
                continue
            rel = old.get(attr.value)
            if rel is None:
                raise ValueError('模板缺少关系：' + attr.value)
            kind, target, mode = key(rel)
            if kind.endswith('/hyperlink') and mode == 'External':
                if key(rel) not in lookup:
                    rid = 'tpl_' + attr.value
                    while rid in current:
                        rid += '_'
                    link = dst.importNode(rel, True)
                    link.setAttribute('Id', rid)
                    dst.documentElement.appendChild(link)
                    lookup[key(rel)] = rid
            elif (not kind.endswith(('/image', '/header', '/footer')) or key(rel) not in lookup
                  or mode == 'External' or 'word/' + target not in files):
                raise ValueError('无法保留模板中的关联内容：' + target)
            elif kind.endswith(('/header', '/footer')):
                headers_and_footers.add('word/' + target)
            attr.value = lookup[key(rel)]
    return dst.toxml(encoding='utf-8'), headers_and_footers


def _field_instructions(root):
    """复杂域的指令可以拆在多个 run 中，不能把缓存的显示文字当作域代码。"""
    stack = []
    for node in _word(root, '*'):
        if node.localName == 'fldSimple':
            yield node.getAttributeNS(W, 'instr')
        elif node.localName == 'fldChar':
            kind = node.getAttributeNS(W, 'fldCharType')
            if kind == 'begin':
                stack.append([])
            elif kind == 'end' and stack:
                yield ''.join(stack.pop())
        elif node.localName == 'instrText' and stack:
            stack[-1].extend(n.data for n in node.childNodes if n.nodeType == n.TEXT_NODE)


def _field_properties(template, candidate, body, headers_and_footers, changes):
    """只保留固定内容实际引用的属性，避免带入无关作者、批注和编辑记录。"""
    if CORE not in template.namelist():
        return
    needed = set()
    roots = [body] + [minidom.parseString(candidate.read(part)) for part in headers_and_footers]
    for root in roots:
        for code in _field_instructions(root):
            match = PROPERTY_FIELD.match(code)
            if match and match[2].upper() in CORE_FIELDS:
                needed.add(CORE_FIELDS[match[2].upper()])
    if not needed:
        return
    src = minidom.parseString(template.read(CORE))
    dst = minidom.parseString(candidate.read(CORE))
    for name in sorted(needed):
        original = src.getElementsByTagNameNS(DC, name)
        if not original:
            continue
        value = ''.join(n.data for n in original[0].childNodes
                        if n.nodeType in (n.TEXT_NODE, n.CDATA_SECTION_NODE))
        for old in list(dst.getElementsByTagNameNS(DC, name)):
            old.parentNode.removeChild(old)
        prop = dst.documentElement.appendChild(dst.createElementNS(DC, 'dc:' + name))
        prop.appendChild(dst.createTextNode(value))
    changes[CORE] = dst.toxml(encoding='utf-8')


def _separate_ids(body, generated):
    # 书签名称可被 REF、链接等引用，不能直接改名。数值 ID 只需在当前文档中唯一。
    names = {b.getAttributeNS(W, 'name').casefold() for b in _word(body, 'bookmarkStart')}
    highest = max((int(b.getAttributeNS(W, 'id')) for b in _word(body, 'bookmarkStart')), default=0)
    new_ids = {}
    for bookmark in _word(generated, 'bookmarkStart'):
        name = bookmark.getAttributeNS(W, 'name')
        if name.casefold() in names:
            raise ValueError('模板与正文的书签重名，请修改其中一个：' + name)
        new_ids[bookmark.getAttributeNS(W, 'id')] = str(highest + len(new_ids) + 1)
    for node in _word(generated, 'bookmarkStart') + _word(generated, 'bookmarkEnd'):
        node.setAttributeNS(W, 'w:id', new_ids[node.getAttributeNS(W, 'id')])
    used = {n.getAttribute('id') for n in body.getElementsByTagNameNS(WP, 'docPr')}
    drawings = generated.getElementsByTagNameNS(WP, 'docPr')
    highest = max((int(n) for n in used | {n.getAttribute('id') for n in drawings}), default=0)
    for node in drawings:
        if node.getAttribute('id') in used:
            highest += 1
            node.setAttribute('id', str(highest))


def _paragraph_styles(body, styles):
    """从正文段落使用的样式查到基样式，每个样式只访问一次。"""
    by_id = {s.getAttributeNS(W, 'styleId'): s for s in _word(styles, 'style')}
    pending = [s.getAttributeNS(W, 'val') for s in _word(body, 'pStyle')]
    while pending:
        style = by_id.pop(pending.pop(), None)
        if style is not None:
            yield style
            pending.extend(s.getAttributeNS(W, 'val') for s in _word(style, 'basedOn'))


def _lists(template, candidate, body, styles, changes):
    """固定段落可直接指定编号，也可以从段落样式及其基样式继承。"""
    refs = list(_word(body, 'numId'))
    for style in _paragraph_styles(body, styles):
        refs.extend(_word(style, 'numId'))
    refs = [n for n in refs if n.getAttributeNS(W, 'val') != '0']
    if not refs:
        return
    inherited = any(n.ownerDocument is styles for n in refs)
    src = minidom.parseString(template.read(NUMBERING))
    dst = minidom.parseString(candidate.read(NUMBERING))
    _namespaces(dst, src)
    for tag in ('num', 'abstractNum'):
        attr = tag + 'Id'
        defs = {n.getAttributeNS(W, attr): n for n in _word(src, tag)}
        first = max((int(n.getAttributeNS(W, attr)) for n in _word(dst, tag)), default=0) + 1
        before = _word(dst, 'num')[0] if tag == 'abstractNum' else None
        remap, copies = {}, []
        for ref in refs:
            old = ref.getAttributeNS(W, 'val')
            if old not in remap:
                if old not in defs or _word(defs[old], 'lvlPicBulletId'):
                    raise ValueError('模板列表定义缺失或使用了图片项目符号')
                remap[old] = str(first + len(remap))
                node = dst.importNode(defs[old], True)
                node.setAttributeNS(W, 'w:' + attr, remap[old])
                dst.documentElement.insertBefore(node, before)
                copies.append(node)
            ref.setAttributeNS(W, 'w:val', remap[old])
        refs = [n for copy in copies for n in _word(copy, 'abstractNumId')]
    changes[NUMBERING] = dst.toxml(encoding='utf-8')
    if inherited:
        changes['word/styles.xml'] = styles.toxml(encoding='utf-8')


def _preserve_page_break(marker, generated, styles):
    """沿用插入位置的段前分页。标题书签不是正文的首个排版块。"""
    breaks = _word(marker, 'pageBreakBefore')
    if not breaks:
        for style in _paragraph_styles(marker, styles):
            breaks = _word(style, 'pageBreakBefore')
            if breaks:
                break
    if not breaks or breaks[0].getAttributeNS(W, 'val').lower() in ('0', 'false', 'off'):
        return
    first = next((n for n in generated.childNodes if n.namespaceURI == W
                  and n.localName in ('p', 'tbl')), None)
    if first is None:
        return
    doc = generated.ownerDocument
    if first.localName == 'tbl':
        # 表格没有段前分页属性。用一个最小行高的空段落承接，避免改动单元格。
        paragraph = doc.createElementNS(W, 'w:p')
        generated.insertBefore(paragraph, first)
        props = paragraph.appendChild(doc.createElementNS(W, 'w:pPr'))
        spacing = props.appendChild(doc.createElementNS(W, 'w:spacing'))
        for name, value in (('before', '0'), ('after', '0'), ('line', '1'), ('lineRule', 'exact')):
            spacing.setAttributeNS(W, 'w:' + name, value)
    else:
        props = next((n for n in first.childNodes if n.localName == 'pPr'), None)
        if props is None:
            props = first.insertBefore(doc.createElementNS(W, 'w:pPr'), first.firstChild)
    # 保留标题、列表和公式段落的原有属性，按 w:pPr 规定的顺序插入分页。
    for node in list(props.childNodes):
        if node.localName == 'pageBreakBefore':
            props.removeChild(node)
    before = next((n for n in props.childNodes if n.nodeType == n.ELEMENT_NODE
                   and n.localName not in ('pStyle', 'keepNext', 'keepLines')), None)
    props.insertBefore(doc.createElementNS(W, 'w:pageBreakBefore'), before)


def _merge(template, candidate):
    doc = minidom.parseString(template.read(DOCUMENT))
    source = minidom.parseString(candidate.read(DOCUMENT))
    _namespaces(doc, source)
    body = _word(doc, 'body')[0]
    generated = _word(source, 'body')[0]
    marker = _marker(body)
    if any(_word(body, name) for name in ('footnoteReference', 'endnoteReference', 'commentReference')):
        raise ValueError('模板固定内容中暂不支持脚注、尾注或批注')
    # Pandoc 只用模板的第一节排版。正文位置属于其他节时，版心必须相同。
    sections = _word(body, 'sectPr')
    if len(sections) > 1:
        sizes = {(section_width(s), section_height(s)) for s in sections}
        if len(sizes) > 1:
            raise ValueError('模板各节版心尺寸不一致，请统一页面大小与边距')
    _separate_ids(body, generated)
    # 普通 Word 模板可能没有 FirstParagraph、Compact 等 Pandoc 样式。
    # LibreOffice 遇到失效引用时还会忽略分页和编号。仅清理生成正文的失效样式。
    styles = minidom.parseString(candidate.read('word/styles.xml'))
    defined = {s.getAttributeNS(W, 'styleId') for s in _word(styles, 'style')}
    for style in _word(generated, 'pStyle'):
        if style.getAttributeNS(W, 'val') not in defined:
            style.parentNode.removeChild(style)
    _preserve_page_break(marker, generated, styles)
    relationships, headers_and_footers = _relationships(template, candidate, body)
    changes = {RELS: relationships}
    _field_properties(template, candidate, body, headers_and_footers, changes)
    _lists(template, candidate, body, styles, changes)
    for child in generated.childNodes:
        if child.nodeType == child.ELEMENT_NODE and child.localName != 'sectPr':
            body.insertBefore(doc.importNode(child, True), marker)
    body.removeChild(marker)
    changes[DOCUMENT] = doc.toxml(encoding='utf-8')
    return changes


def fill_template(template_path, candidate_path):
    """保留生成文档的样式、公式、脚注及媒体包，仅在填充成功后替换候选文档。"""
    path = Path(candidate_path)
    try:
        if path.samefile(template_path):
            raise ValueError('不能覆盖原模板')
        with tempfile.TemporaryDirectory(dir=path.parent) as folder:
            result = Path(folder) / 'filled.docx'
            with ZipFile(template_path) as template, ZipFile(path) as candidate:
                changes = _merge(template, candidate)
                with ZipFile(result, 'w') as out:
                    for item in candidate.infolist():
                        name = item.filename
                        out.writestr(item, changes[name] if name in changes else candidate.read(item))
            os.replace(result, path)
    except (BadZipFile, OSError, KeyError, ExpatError, IndexError) as error:
        raise ValueError('无法填充 DOCX 模板：%s' % error) from error
