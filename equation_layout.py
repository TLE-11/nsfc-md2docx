"""按段落或单元格的可用宽度缩小超宽图片，给原生显示公式生成 OMML 多行结构。

宽度是保守估计（pt），不是字体排版引擎。复杂不可拆分项超宽时明确失败，
不缩小字号、栅格化或截断数学内容。m:eqArr 结构见 Microsoft Open XML 文档：
https://learn.microsoft.com/dotnet/api/documentformat.openxml.math.equationarray
"""
from xml.dom import minidom
from bisect import bisect_right
import unicodedata


class LayoutError(ValueError):
    pass


def children(node, tag=None):
    return [n for n in node.childNodes if n.nodeType == n.ELEMENT_NODE
            and (tag is None or n.tagName == tag)]


def child(node, tag):
    return next(iter(children(node, tag)), None) if node is not None else None


def number(node, attr, default=0):
    value = node.getAttribute(attr) if node is not None else ''
    return float(value) if value else default


def element(doc, tag, **attrs):
    node = doc.createElement(tag)
    for key, value in attrs.items():
        node.setAttribute(key.replace('_', ':'), str(value))
    return node


def text(node):
    return ''.join(n.data if n.nodeType == n.TEXT_NODE else text(n)
                   for n in node.childNodes)


def glyph_width(value, em):
    width = 0
    for char in value:
        if unicodedata.combining(char):
            continue
        if char in 'il., ': factor = .35
        elif char in 'MW': factor = 1
        elif char in '+−-=<>≤≥≈≠≡∈': factor = 1
        elif unicodedata.east_asian_width(char) in ('W', 'F'): factor = 1.1
        else: factor = .7
        width += factor * em
    return width


def math_width(node, em):
    tag = node.tagName
    if tag.endswith('Pr'):
        return 0
    if tag == 'm:r':
        size = child(child(node, 'w:rPr'), 'w:sz')
        em = number(size, 'w:val', em * 2) / 2
        return sum(glyph_width(text(t), em) for t in children(node, 'm:t'))
    if tag in ('m:sSub', 'm:sSup', 'm:sSubSup'):
        base = child(node, 'm:e')
        scripts = [math_width(n, em * .75) for n in children(node)
                   if n.tagName in ('m:sub', 'm:sup')]
        return (math_width(base, em) if base else 0) + max(scripts, default=0) + .15 * em
    if tag == 'm:f':
        return max((math_width(n, em) for n in children(node)
                    if n.tagName in ('m:num', 'm:den')), default=0) + .7 * em
    if tag == 'm:eqArr':
        columns = []
        for row in children(node, 'm:e'):
            segments = [0]
            for part in children(row):
                if child(child(part, 'm:rPr'), 'm:aln') is not None:
                    segments.append(0)
                segments[-1] += math_width(part, em)
            for i, value in enumerate(segments):
                if i == len(columns): columns.append(value)
                else: columns[i] = max(columns[i], value)
        return sum(columns)
    if tag == 'm:m':
        rows = [children(n, 'm:e') for n in children(node, 'm:mr')]
        cols = max((len(row) for row in rows), default=0)
        return sum(max((math_width(row[i], em) for row in rows if i < len(row)),
                       default=0) for i in range(cols)) + max(0, cols - 1) * em
    extra = {'m:d': 2, 'm:rad': 1, 'm:nary': 2, 'm:func': .5,
             'm:borderBox': .6}.get(tag, 0) * em
    return sum(math_width(n, em) for n in children(node)) + extra


def math_height(node, em):
    """估计不可跨页的数学对象总高度；与横向估计一样留有字体替换余量。"""
    tag = node.tagName
    if tag.endswith('Pr'):
        return 0
    if tag == 'm:r':
        size = child(child(node, 'w:rPr'), 'w:sz')
        return number(size, 'w:val', em * 2) / 2 * 1.3
    if tag in ('m:eqArr', 'm:m'):
        rows = children(node, 'm:e' if tag == 'm:eqArr' else 'm:mr')
        return sum(math_height(row, em) for row in rows) + max(0, len(rows) - 1) * .4 * em
    if tag == 'm:f':
        return sum(math_height(n, em) for n in children(node)
                   if n.tagName in ('m:num', 'm:den')) + .5 * em
    base = max((math_height(n, em) for n in children(node)), default=0)
    extra = {'m:sSub': .5, 'm:sSup': .5, 'm:sSubSup': 1,
             'm:rad': .4, 'm:nary': 1.5, 'm:borderBox': .4,
             'm:limLow': .7, 'm:limUpp': .7}.get(tag, 0)
    return base + extra * em


def split_rows(nodes, limit, em):
    """只在最外层二元运算符前断行，结构节点及成对括号保持完整。"""
    widths = [math_width(n, em) for n in nodes]
    cumulative = [0]
    for width in widths:
        cumulative.append(cumulative[-1] + width)
    breaks, depth = [], 0
    for i, node in enumerate(nodes):
        if node.tagName != 'm:r' or node.getElementsByTagName('m:nor'):
            continue
        value = ''.join(text(t) for t in children(node, 'm:t'))
        if depth == 0 and value in ('+', '−', '-', '=', '<', '>', '≤', '≥', '≈', '≠', '≡') and i:
            breaks.append(i)
        for char in value:
            if char in '([{': depth += 1
            elif char in ')]}': depth = max(0, depth - 1)
    rows, start = [], 0
    break_widths = [cumulative[i] for i in breaks]
    while cumulative[-1] - cumulative[start] > limit:
        choice = bisect_right(break_widths, cumulative[start] + limit) - 1
        if choice < 0 or breaks[choice] <= start:
            raise LayoutError('存在无法安全自动换行的公式项；请用 aligned 显式分行或调整页面宽度')
        end = breaks[choice]
        rows.append(nodes[start:end])
        start = end
    rows.append(nodes[start:])
    return rows


def wrap_math(math, limit, em):
    if math_width(math, em) <= limit:
        return False
    nodes = children(math)
    # 已有 aligned 保留行序；只有超宽时才重新分行并统一左侧对齐点。
    if len(nodes) == 1 and nodes[0].tagName == 'm:eqArr':
        rows = []
        for row in children(nodes[0], 'm:e'):
            rows.extend(split_rows(children(row), limit, em))
    else:
        rows = split_rows(nodes, limit, em)
    doc = math.ownerDocument
    array = element(doc, 'm:eqArr')
    props = element(doc, 'm:eqArrPr')
    for tag, value in (('baseJc', 'center'), ('maxDist', 0), ('objDist', 0)):
        props.appendChild(element(doc, 'm:' + tag, m_val=value))
    array.appendChild(props)
    for row in rows:
        base = element(doc, 'm:e')
        marker = element(doc, 'm:r')
        rpr = element(doc, 'm:rPr')
        rpr.appendChild(element(doc, 'm:aln'))
        marker.appendChild(rpr)
        base.appendChild(marker)
        for node in row:
            # 旧行的对齐点可能把新行扩张；只移除对齐属性，不移除文本。
            for alignment in list(node.getElementsByTagName('m:aln')):
                alignment.parentNode.removeChild(alignment)
            base.appendChild(node)
        array.appendChild(base)
    for node in list(math.childNodes):
        math.removeChild(node)
    math.appendChild(array)
    return True


def section_width(section):
    page, margin = child(section, 'w:pgSz'), child(section, 'w:pgMar')
    width = number(page, 'w:w', 11906) - number(margin, 'w:left', 1797) - number(margin, 'w:right', 1797)
    width -= number(margin, 'w:gutter')
    cols = child(section, 'w:cols')
    explicit = children(cols, 'w:col') if cols else []
    if explicit:
        width = min(number(c, 'w:w', width) for c in explicit)
    else:
        count = max(1, number(cols, 'w:num', 1))
        width = (width - (count - 1) * number(cols, 'w:space', 720)) / count
    return width / 20


def document_width(xml):
    sections = minidom.parseString(xml).getElementsByTagName('w:sectPr')
    return min((section_width(s) for s in sections), default=415.6)


def section_height(section):
    page, margin = child(section, 'w:pgSz'), child(section, 'w:pgMar')
    return (number(page, 'w:h', 16838) - number(margin, 'w:top', 1440)
            - number(margin, 'w:bottom', 1440)) / 20


def document_height(xml):
    sections = minidom.parseString(xml).getElementsByTagName('w:sectPr')
    return min((section_height(s) for s in sections), default=697.9)


def paragraph_dimensions(doc, fallback, measure):
    widths, pending = {}, []
    for p in doc.getElementsByTagName('w:p'):
        pending.append(p)
        section = child(child(p, 'w:pPr'), 'w:sectPr')
        if section is not None:
            width = measure(section)
            widths.update((n, width) for n in pending)
            pending = []
    body = child(doc.documentElement, 'w:body')
    section = child(body, 'w:sectPr')
    widths.update((p, measure(section) if section else fallback) for p in pending)
    return widths


def container_width(node, page, inherited=None):
    """表格用单元格/网格宽度，普通段落用所在节的版心宽度。"""
    parent = node.parentNode
    while parent is not None and parent.nodeType != parent.DOCUMENT_NODE:
        if parent.tagName == 'w:tc':
            tc = parent
            table = tc.parentNode
            while table.tagName != 'w:tbl':
                table = table.parentNode
            outer = container_width(table, page, inherited)
            table_props = child(table, 'w:tblPr')
            outer -= max(0, number(child(table_props, 'w:tblInd'), 'w:w')) / 20
            preferred = child(table_props, 'w:tblW')
            preferred_value = number(preferred, 'w:w')
            if preferred is not None and preferred_value > 0:
                if preferred.getAttribute('w:type') == 'dxa':
                    outer = min(outer, preferred_value / 20)
                elif preferred.getAttribute('w:type') == 'pct':
                    outer *= min(1, preferred_value / 5000)
            cell_width = child(child(tc, 'w:tcPr'), 'w:tcW')
            value = number(cell_width, 'w:w')
            kind = cell_width.getAttribute('w:type') if cell_width else ''
            grid = child(table, 'w:tblGrid')
            sizes = [number(c, 'w:w') for c in children(grid, 'w:gridCol')] if grid else []
            start = 0
            for other in children(tc.parentNode, 'w:tc'):
                span = int(number(child(child(other, 'w:tcPr'), 'w:gridSpan'), 'w:val', 1))
                if other is tc:
                    break
                start += span
            grid_width = (sum(sizes[start:start + span]) / max(sum(sizes), outer * 20) * outer
                          if sum(sizes) > 0 else None)
            if value > 0 and kind == 'dxa':
                width = value / 20
            elif value > 0 and kind == 'pct':
                width = outer * value / 5000
            else:
                width = outer / max(1, len(children(tc.parentNode, 'w:tc')))
            if grid_width is not None:
                width = min(width, grid_width)
            # 每一侧独立继承，单元格可能只覆盖表格或表格样式中的一侧。
            margins = [child(child(tc, 'w:tcPr'), 'w:tcMar'), child(table_props, 'w:tblCellMar')]
            style = child(table_props, 'w:tblStyle')
            if inherited and style:
                margins.append(inherited(style.getAttribute('w:val'), 'w:tblPr', 'w:tblCellMar'))
            padding = 0
            for logical, physical in [('w:start', 'w:left'), ('w:end', 'w:right')]:
                for margin in margins:
                    side = child(margin, logical) or child(margin, physical)
                    if side is not None:
                        break
                padding += number(side, 'w:w', 108) / 20
            return min(width, outer) - padding
        parent = parent.parentNode
    return page


def list_indents(xml):
    """按编号实例和级别取缩进。只覆盖起始序号时仍沿用抽象编号的缩进。"""
    root = minidom.parseString(xml).documentElement
    levels = {}
    for abstract in children(root, 'w:abstractNum'):
        levels[abstract.getAttribute('w:abstractNumId')] = {
            level.getAttribute('w:ilvl'): child(child(level, 'w:pPr'), 'w:ind')
            for level in children(abstract, 'w:lvl')}
    result = {}
    for num in children(root, 'w:num'):
        ref = child(num, 'w:abstractNumId')
        if ref is None:
            continue
        num_id = num.getAttribute('w:numId')
        for level, indent in levels.get(ref.getAttribute('w:val'), {}).items():
            result[num_id, level] = indent
        for override in children(num, 'w:lvlOverride'):
            indent = child(child(child(override, 'w:lvl'), 'w:pPr'), 'w:ind')
            if indent is not None:
                result[num_id, override.getAttribute('w:ilvl')] = indent
    return result


def fit_images(p, inlines, page_width, page_height, style_id, inherited, indents):
    """按版心和段落格式容纳行内图片，保留原有文字、链接和图片关系。"""
    ppr = child(p, 'w:pPr')
    direct = child(ppr, 'w:ind')
    base = inherited(style_id, 'w:pPr', 'w:ind')
    num = child(ppr, 'w:numPr') or inherited(style_id, 'w:pPr', 'w:numPr')
    num_id, level = child(num, 'w:numId'), child(num, 'w:ilvl')
    listed = indents.get((num_id.getAttribute('w:val'), level.getAttribute('w:val') if level else '0')) if num_id else None
    em = number(inherited(style_id, 'w:rPr', 'w:sz'), 'w:val', 24) / 2

    def indent(*names):
        for props in (direct, listed, base):
            if props is None:
                continue
            # 列表的悬挂缩进只给序号用，图片从列表正文位置开始，不再叠加样式首行缩进。
            if 'w:firstLine' in names and (props.hasAttribute('w:hanging') or props.hasAttribute('w:hangingChars')):
                return 0
            for name in names:
                if props.hasAttribute(name + 'Chars'):
                    return number(props, name + 'Chars') * em / 100
                if props.hasAttribute(name):
                    return number(props, name) / 20
        return 0

    # 段后间距和行距可以来自不同层级，不能在首个 w:spacing 处停止查找。
    spacing = child(ppr, 'w:spacing')

    def spacing_value(attr):
        props = spacing
        if props is None or not props.hasAttribute(attr):
            props = inherited(style_id, 'w:pPr', 'w:spacing', attr)
        return props.getAttribute(attr) if props else ''

    available = container_width(p, page_width, inherited) - indent('w:start', 'w:left') - indent('w:end', 'w:right')
    # 行内图片不能跨页。除段前段后外，给文字基线留一个字号，表格另留一行表头。
    gap = sum(float(spacing_value(attr) or 0) for attr in ('w:before', 'w:after'))
    vertical = page_height - gap / 20 - em
    if p.ownerDocument.documentElement.tagName == 'w:footnotes':
        # 脚注还要容纳正文引用行、分隔线和间距，按版心和字号保守预留。
        vertical -= max(6 * em, .1 * page_height)
    if p.parentNode.tagName == 'w:tc':
        vertical -= 2 * em
    first = max(0, indent('w:firstLine'))
    # 独立图片沿用正文或紧凑段落时会多缩进两字符，不能把这个缩进叠加到满宽图片上。
    if (first and num is None
            and not (direct and (direct.hasAttribute('w:firstLine') or direct.hasAttribute('w:firstLineChars')))
            and not any(p.getElementsByTagName(tag) for tag in ('m:oMath', 'w:footnoteReference', 'w:endnoteReference'))
            and not any(text(t).strip() for t in p.getElementsByTagName('w:t'))):
        if ppr is None:
            ppr = element(p.ownerDocument, 'w:pPr')
            p.insertBefore(ppr, p.firstChild)
        if direct is None:
            direct = element(p.ownerDocument, 'w:ind')
            ppr.insertBefore(direct, child(ppr, 'w:jc') or child(ppr, 'w:rPr') or child(ppr, 'w:sectPr'))
        direct.setAttribute('w:firstLineChars', '0')
        direct.setAttribute('w:firstLine', '0')
        first = 0
    # 固定行距会裁掉超出行高的图片。仅在图段把原行高改为最小值，不改模板样式。
    if spacing_value('w:lineRule') == 'exact':
        line = spacing_value('w:line')
        if ppr is None:
            ppr = p.insertBefore(element(p.ownerDocument, 'w:pPr'), p.firstChild)
        if spacing is None:
            spacing = element(p.ownerDocument, 'w:spacing')
            ppr.insertBefore(spacing, direct or child(ppr, 'w:jc') or child(ppr, 'w:rPr') or child(ppr, 'w:sectPr'))
        if line:
            spacing.setAttribute('w:line', line)
        spacing.setAttribute('w:lineRule', 'atLeast')
    for inline in inlines:
        # Pandoc 未写水平间距时，LibreOffice 仍会在两侧各留约 9 pt。
        # 显式间距按原值保留，和 wp:extent 一样以 EMU 为单位。
        limit = int((available - first) * 12700)
        for attr in ('distL', 'distR'):
            if not inline.hasAttribute(attr):
                inline.setAttribute(attr, '0')
            limit -= int(inline.getAttribute(attr))
        max_height = int(vertical * 12700) - int(number(inline, 'distT') + number(inline, 'distB'))
        if limit <= 0:
            raise LayoutError('图片可用宽度不足，请检查段落缩进或表格列宽')
        if max_height <= 0:
            raise LayoutError('图片可用高度不足，请检查页面高度或段落间距')
        extent = child(inline, 'wp:extent')
        cx, cy = number(extent, 'cx'), number(extent, 'cy')
        if cx <= 0 or cy <= 0 or (cx <= limit and cy <= max_height):
            continue
        scale = min(limit / cx, max_height / cy)
        width, height = max(1, round(cx * scale)), max(1, round(cy * scale))
        # Word 和 LibreOffice 都应看到相同的外框和图片本身尺寸。
        picture = inline.getElementsByTagName('pic:pic')[0]
        transform = child(child(picture, 'pic:spPr'), 'a:xfrm')
        for size in (extent, child(transform, 'a:ext')):
            if size is None:
                continue
            size.setAttribute('cx', str(width))
            size.setAttribute('cy', str(height))


def layout_equations(xml, styles_xml, page_width=415.6, page_height=697.9, indents=None):
    doc, styles = minidom.parseString(xml), minidom.parseString(styles_xml)
    style_map = {s.getAttribute('w:styleId'): s for s in styles.getElementsByTagName('w:style')}
    default_style = next((sid for sid, s in style_map.items() if s.getAttribute('w:type') == 'paragraph'
                          and s.getAttribute('w:default') in ('1', 'true', 'on')), 'Normal')
    defaults = child(child(child(styles.documentElement, 'w:docDefaults'), 'w:pPrDefault'), 'w:pPr')

    def inherited(style_id, group, prop, attr=None):
        seen = set()
        while style_id in style_map and style_id not in seen:
            seen.add(style_id)
            st = style_map[style_id]
            value = child(child(st, group), prop)
            if value is not None and (not attr or value.hasAttribute(attr)):
                return value
            based = child(st, 'w:basedOn')
            style_id = based.getAttribute('w:val') if based else ''
        return child(defaults, prop) if group == 'w:pPr' and attr else None

    # 普通 Word 模板可能没有 Pandoc 的 Compact 样式。表格中留下这种悬空
    # 引用时，LibreOffice 会忽略图片的行距，甚至把其他单元格排到错误的列。
    if 'Compact' not in style_map:
        for table in doc.getElementsByTagName('w:tbl'):
            if table.getElementsByTagName('pic:pic'):
                for style in table.getElementsByTagName('w:pStyle'):
                    if style.getAttribute('w:val') == 'Compact':
                        style.parentNode.removeChild(style)

    widths = paragraph_dimensions(doc, page_width, section_width)
    heights = paragraph_dimensions(doc, page_height, section_height)
    wrapped = 0
    for p in doc.getElementsByTagName('w:p'):
        ppr = child(p, 'w:pPr')
        style = child(ppr, 'w:pStyle')
        style_id = style.getAttribute('w:val') if style else ''
        pictures = [n for n in p.getElementsByTagName('wp:inline') if n.getElementsByTagName('pic:pic')]
        if pictures:
            if style is not None and style_id not in style_map:
                ppr.removeChild(style)
                style_id = ''
            fit_images(p, pictures, widths[p], heights[p], style_id or default_style, inherited, indents or {})
        if style_id not in ('EquationNumbered', 'EquationPara'):
            continue
        displays = children(p, 'm:oMathPara')
        if not displays:
            continue  # latex 中转源码不改写为数学多行结构。
        em = number(inherited(style_id, 'w:rPr', 'w:sz'), 'w:val', 24) / 2
        indent = child(ppr, 'w:ind') or inherited(style_id, 'w:pPr', 'w:ind')
        available = container_width(p, widths[p], inherited) - (number(indent, 'w:left') + number(indent, 'w:right')) / 20
        numbered = style_id == 'EquationNumbered'
        label = ''.join(text(n) for n in p.getElementsByTagName('w:t'))
        reserve = max(3 * em, glyph_width(label, em) + em) if numbered else 0
        budget = (available - reserve) * .82  # 给字体替换、运算符间距留下余量。
        if budget <= em:
            raise LayoutError('公式可用宽度不足，请检查页面或表格列宽')
        for display in displays:
            for math in children(display, 'm:oMath'):
                wrapped += int(wrap_math(math, budget, em))
        spacing = child(ppr, 'w:spacing') or inherited(style_id, 'w:pPr', 'w:spacing')
        vertical_space = (number(spacing, 'w:before') + number(spacing, 'w:after')) / 20
        if sum(math_height(d, em) for d in displays) + vertical_space > heights[p] * .85:
            raise LayoutError('公式高度超过单页可用高度；请拆成多个独立公式或调整页面高度')
        if numbered:
            for old in children(ppr, 'w:tabs'):
                ppr.removeChild(old)
            tabs = element(doc, 'w:tabs')
            tabs.appendChild(element(doc, 'w:tab', w_val='center', w_pos=round((available - reserve) * 10)))
            tabs.appendChild(element(doc, 'w:tab', w_val='right', w_pos=round(available * 20)))
            ppr.appendChild(tabs)
            lead = element(doc, 'w:r')
            lead.appendChild(element(doc, 'w:tab'))
            p.insertBefore(lead, displays[0])
    return doc.toxml(), wrapped
