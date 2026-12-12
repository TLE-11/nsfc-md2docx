"""图表题注自动编号，与公式编号相互独立。"""
from collections import Counter
import re
from xml.etree import ElementTree as ET

import pre


KINDS = {'图': 'Figure', '表': 'Table'}
TITLE = re.compile(r'^ {0,3}(?:\*\*|__)?([图表])[ \t]*([0-9]+)(?:\*\*|__)?[ \t]*[：:]')
# 已有 Markdown 链接保留自己的跳转目标，不在链接内嵌套 REF 域。
# 跳过公式、图片替代文本、普通词及不同编号体系（如图 2.1、表 3-2）。
REFERENCE = re.compile(
    pre.REF_LITERAL + r'|https?://[^\s，。；]+'
    r'|(?P<kind>(?<![地视意蓝草截插试版拼绘构附])图|(?<![列代发报填制图附手钟仪])表)'
    r'[ \t]*(?P<old>[0-9]+)(?![0-9A-Za-z]|[.．–—－-][0-9])', re.M)
TOKEN = re.compile(r'⟦CAP(SEQ|REF):(Figure|Table):([0-9]+)⟧')


def separate_titles(text, mark=None):
    """独占一行的题注自成一段，避免相邻图片、题注和正文粘成同一段。"""
    lines = []
    for code, line in pre.iter_noncode_lines(text):
        title = None if code else TITLE.match(line)
        if title:
            if mark:
                line = line[:title.start(2)] + mark(*title.groups()) + line[title.end(2):]
            line = '\n' + line + '\n'
        lines.append(line)
    return '\n'.join(lines)


def prepare(text, stats):
    """先为题注编号，再处理前向和后向引用。旧号重复时不猜测作者意图。"""
    targets, counts = {}, Counter()
    warnings = stats.setdefault('caption_warnings', [])

    def mark(kind, old):
        counts[kind] += 1
        if (kind, old) in targets:
            warnings.append('%s %s 题注编号重复，相应引用保留原文' % (kind, old))
            targets[kind, old] = None
        else:
            targets[kind, old] = counts[kind]
        return '⟦CAPSEQ:%s:%d⟧' % (KINDS[kind], counts[kind])

    def reference(match):
        kind, old = match.group('kind', 'old')
        if not kind:
            return match[0]
        if (kind, old) not in targets:
            warnings.append('找不到%s %s 的题注，引用保留原文' % (kind, old))
        number = targets.get((kind, old))
        if number is None:
            return match[0]
        return match[0][:-len(old)] + '⟦CAPREF:%s:%d⟧' % (KINDS[kind], number)

    return pre.map_references(separate_titles(text, mark), REFERENCE, reference)


def bookmark(kind, number):
    return 'cap_%s_%s' % ('fig' if kind == 'Figure' else 'tbl', number)


def render(xml, ids):
    """书签只包住题注数字，引用处沿用原文的「图」「表」及字符样式。"""
    if '⟦CAP' not in xml:
        return xml
    import post

    def replace_run(match):
        run = match[0]
        if '⟦CAP' not in run:
            return run
        style = re.search(r'<w:rPr>.*?</w:rPr>', run, re.S)

        def field(token):
            operation, kind, number = token.groups()
            name = bookmark(kind, number)
            value = '<w:r>%s<w:t>%s</w:t></w:r>' % (style[0] if style else '', number)
            if operation == 'REF':
                return '<w:fldSimple w:instr=" REF %s \\h ">%s</w:fldSimple>' % (name, value)
            bid = ids.take()
            return ('<w:bookmarkStart w:id="%d" w:name="%s"/>'
                    '<w:fldSimple w:instr=" SEQ %s \\* ARABIC ">%s</w:fldSimple>'
                    '<w:bookmarkEnd w:id="%d"/>' % (bid, name, kind, value, bid))

        return post.replace_token_runs(run, TOKEN, field)

    return post.RUN_RE.sub(replace_run, xml)


def verify(prepared, parts):
    """核对域的目标与显示值，以及题注编号和书签的实际绑定。"""
    expected = Counter(TOKEN.findall(prepared))
    if not expected:
        return []
    w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    actual, names = Counter(), Counter()
    for data in parts.values():
        root = ET.fromstring(data)
        names.update(b.get(w + 'name') for b in root.iter(w + 'bookmarkStart'))
        for para in root.iter(w + 'p'):
            for index, node in enumerate(para):
                if node.tag != w + 'fldSimple':
                    continue
                command = node.get(w + 'instr', '').split()
                if len(command) < 2 or command[0] != 'SEQ' or command[1] not in KINDS.values():
                    continue
                kind, number = command[1], ''.join(node.itertext())
                name = bookmark(kind, number)
                if (index == 0 or index + 1 == len(para)
                        or para[index - 1].tag != w + 'bookmarkStart'
                        or para[index - 1].get(w + 'name') != name
                        or para[index + 1].tag != w + 'bookmarkEnd'
                        or para[index - 1].get(w + 'id') != para[index + 1].get(w + 'id')):
                    return ['图表题注书签与编号不符: ' + name]
                actual['SEQ', kind, number] += 1
        for field in root.iter(w + 'fldSimple'):
            ref = re.search(r'\bREF cap_(fig|tbl)_(\d+)\b', field.get(w + 'instr', ''))
            if ref:
                if ''.join(field.itertext()) != ref[2]:
                    return ['图表引用与显示值不符: ' + ref[0]]
                actual['REF', 'Figure' if ref[1] == 'fig' else 'Table', ref[2]] += 1
    if actual != expected or any(names[bookmark(k, n)] != 1 for _, k, n in expected):
        return ['图表编号、书签或引用目标与原稿不符']
    return []
