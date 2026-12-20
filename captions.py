"""图表题注自动编号，与公式编号相互独立。"""
from collections import Counter
import re
from xml.etree import ElementTree as ET

import pre


KINDS = {'图': 'Figure', '表': 'Table'}
TITLE = re.compile(r'^ {0,3}(?:\*\*|__)?([图表])[ \t]*([0-9]+)(?:\*\*|__)?[ \t]*[：:]')
# “折线图 7 张”“数据表 5 列”是数量，“表 5 列出结果”仍是引用。
# 每个数字都单独检查，避免把“图 7 和 9 名专家”中的人数当作图号。
# 复合单位可凭分隔符识别。独立单位按完整单词匹配，避免把 Mean 的首字母当作单位。
MEASURE = (r'(?:[A-Za-zµμΩ]+[ \t]*(?:[/·][ \t]*[A-Za-zµμΩ]+|[%％])'
           r'|(?:[afpnuµμmcdhkMGTPE]?(?:[mgsAlLMKWJVCFHNSTΩU]|Hz|Pa|mol|cd|eV|Wh|Ah|rad|bit|bps|Da|IU)'
           r'|[kKMGTPE]i?B|dB[mA]?|min|h|rpm|ppm|ppb|mmHg|cmH2O)(?![A-Za-z]))')
# 「图 7（A）」是分图引用，括号内单个英文字母不能直接判为单位。
PAREN_UNIT = r'[(（][ \t]*(?![A-Za-z][ \t]*[)）])(?:[%％‰℃℉]|°[CF]|' + MEASURE + r')[ \t]*[)）]'
QUANTITY = (r'(?:[张幅份个项条页种次套行年月日点人台篇件秒%％‰℃℉°]|名(?!称|为)|位(?!于|置)|'
            r'例(?!如)|列(?!出|举|明|示|有|为|入)|组(?!成)|米(?!氏)|克(?!服)|升(?!高|降|级)|'
            r'[千兆分厘毫微纳皮](?:[米克升秒伏安瓦帕]|赫兹)|公里|公斤|摄氏度|分钟|小时|分贝|'
            r'[×·*xX][ \t]*10|[eE][+−-]?\d|' + MEASURE + '|' + PAREN_UNIT + ')')
# 先看完当前数字所在的量，不能把「9~15 mg/L」的起点或「9,000」的首位当成图号。
# 单纯的「图 7~9」仍按并列引用处理，后面再接「与 9 mg/L」也只保护最后的量。
GAP = r'(?:\*\*|__)?' + pre.REF_SPACE + r'(?:\*{1,2}|_{1,2})?'
VALUE_SUFFIX = r'(?:,\d{3}(?!\d)|[.．]\d|' + GAP + r'(?:[±∓]|\+/-|-/\+|' + QUANTITY + '))'
MEASURE_RANGE = GAP + r'[~～至–—－-]' + GAP + r'[+−-]?[0-9]+' + VALUE_SUFFIX
ITEM = (r'(?:\*\*[0-9]+\*\*|__[0-9]+__|[0-9]+)(?![0-9A-Za-z]|[–—－-][0-9])'
        r'(?!' + VALUE_SUFFIX + '|' + MEASURE_RANGE + ')')
# 允许首项连同“图”一起加粗，如 **图 7**、**9**。只替换数字，保留原标记。
SERIES = ITEM + r'(?:(?:\*\*|__)?' + pre.REF_SPACE + r'[、和及与或至~～]' + pre.REF_SPACE + ITEM + r')*'
# 已有 Markdown 链接保留自己的跳转目标，不在链接内嵌套 REF 域。
# 跳过公式、图片替代文本、普通词及不同编号体系（如图 2.1、表 3-2）。
REFERENCE = re.compile(
    pre.REF_LITERAL + r'|https?://[^\s，。；]+'
    r'|(?P<kind>(?<![地视意蓝草截插试版拼绘构附])图|(?<![列代发报填制图附手钟仪])表)'
    + pre.REF_AFTER_NAME + SERIES, re.M)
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
        kind = match.group('kind')
        if not kind:
            return match[0]

        def replace_number(item):
            old = item[0]
            if (kind, old) not in targets:
                warnings.append('找不到%s %s 的题注，引用保留原文' % (kind, old))
            number = targets.get((kind, old))
            if number is None:
                return old
            return '⟦CAPREF:%s:%d⟧' % (KINDS[kind], number)

        return re.sub(r'[0-9]+', replace_number, match[0])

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


def verify(prepared, parts, numbering_issues):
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
            # Pandoc 也会把独立图片的说明输出为题注。图片替代文本不能被改写，
            # 但实际显示的手工编号不能悄悄撞上自动编号。
            style = para.find(w + 'pPr/' + w + 'pStyle')
            if style is not None and style.get(w + 'val') in ('Caption', 'ImageCaption', 'TableCaption'):
                title = TITLE.match(''.join(para.itertext()).strip())
                if (title and expected['SEQ', KINDS[title[1]], title[2]]
                        and not any(' SEQ ' in f.get(w + 'instr', '') for f in para.iter(w + 'fldSimple'))):
                    numbering_issues.append('手工题注%s %s 与自动编号重复，请将题注单独写在一行'
                                            % title.groups())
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
