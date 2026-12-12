"""真实模板填充。直接核对成品正文顺序、编号和外部关系。"""
from base64 import b64decode
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[1]
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


class TemplateTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temp = tempfile.TemporaryDirectory(prefix='nsfc-template-')
        cls.addClassCleanup(temp.cleanup)
        cls.work = Path(temp.name)
        for source in ROOT.glob('*.py'):
            shutil.copy2(source, cls.work)
        cls.template = cls.work / '申请书.docx'
        cls.out = cls.work / 'output.docx'
        (cls.work / 'body.md').write_text(
            '# 研究方法\n\n见式（9）和[数据](https://example.org/data)。\n\n'
            '$$x=1 \\tag{9}$$\n\n1. 正文列表\n\n![](data.png)', encoding='utf-8')
        cls.cover = (ROOT / 'example/fixtures/assets/plot.png').read_bytes()
        cls.data = b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/'
                             'x8AAwMCAO+aBwAAAABJRU5ErkJggg==')
        (cls.work / 'cover.png').write_bytes(cls.cover)
        (cls.work / 'data.png').write_bytes(cls.data)

    def convert(self, template, mode='omml', remove_style=None, inherit_list=False,
                source='body.md', extra_styles=b''):
        subprocess.run(['pandoc', '-f', 'markdown', '-o', self.template.name],
                       cwd=self.work, check=True, input=template, encoding='utf-8')
        if remove_style or inherit_list or extra_styles:
            with ZipFile(self.template) as z:
                parts = {n: z.read(n) for n in z.namelist()}
            if inherit_list:
                # 将模板列表的直接编号移到段落样式，模拟 Word 保存的自定义样式。
                xml = parts['word/document.xml']
                numbering = re.search(rb'<w:numPr>.*?</w:numPr>', xml, re.S)[0]
                parts['word/document.xml'] = re.sub(
                    rb'<w:pPr>(?:(?!</w:pPr>).)*?<w:numPr>.*?</w:numPr>.*?</w:pPr>',
                    b'<w:pPr><w:pStyle w:val="FixedList"/></w:pPr>', xml, flags=re.S)
                extra_styles += (b'<w:style w:type="paragraph" w:styleId="FixedList"><w:name w:val="Fixed List"/>'
                                 b'<w:pPr>' + numbering + b'</w:pPr></w:style>')
            if extra_styles:
                parts['word/styles.xml'] = parts['word/styles.xml'].replace(
                    b'</w:styles>', extra_styles + b'</w:styles>')
            with ZipFile(self.template, 'w') as out:
                for n, data in parts.items():
                    if remove_style and n == 'word/styles.xml':
                        pattern = rb'<w:style [^>]*w:styleId="' + remove_style.encode() + rb'".*?</w:style>'
                        data = re.sub(pattern, b'', data, flags=re.S)
                    out.writestr(n, data)
        return self.fill(source, mode)

    def fill(self, source, mode, *options):
        original = self.template.read_bytes()
        result = subprocess.run([sys.executable, 'md2docx.py', source, '--template', self.template.name,
                                 '--math-mode', mode, '-o', self.out.name, *options],
                                cwd=self.work, capture_output=True, text=True)
        self.assertEqual(self.template.read_bytes(), original)
        return result

    def test_template_fields_keep_only_referenced_properties(self):
        subprocess.run(['pandoc', '-f', 'markdown', '-o', self.template.name], cwd=self.work,
                       check=True, input='Cover AUTHOR\n\n{{正文}}', encoding='utf-8')
        with ZipFile(self.template) as z:
            base = {n: z.read(n) for n in z.namelist()}
        dc = '{http://purl.org/dc/elements/1.1/}'
        core = ET.fromstring(base['docProps/core.xml'])
        for name, value in [('title', 'A & B'), ('subject', '申请类别'), ('creator', 'Alice'),
                            ('description', 'private notes')]:
            prop = core.find(dc + name)
            if prop is None:
                prop = ET.SubElement(core, dc + name)
            prop.text = value
        base['docProps/core.xml'] = ET.tostring(core)
        title = (b'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TI</w:instrText></w:r>'
                 b'<w:r><w:instrText>TLE \\* MERGEFORMAT</w:instrText></w:r>'
                 b'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>cached</w:t></w:r>'
                 b'<w:r><w:fldChar w:fldCharType="end"/></w:r>')
        subject = b'<w:fldSimple w:instr=" DOCPROPERTY &quot;Subject&quot; "><w:r><w:t>old</w:t></w:r></w:fldSimple>'
        for location in ('cover', 'header_footer'):
            parts = base.copy()
            body = parts['word/document.xml']
            if location == 'cover':
                cover = title + subject
            else:
                cover = b'<w:fldSimple w:instr=" AUTHOR "/>'
                refs = ''
                for kind, tag, field in [('header', 'hdr', title), ('footer', 'ftr', subject)]:
                    refs += f'<w:{kind}Reference w:type="default" r:id="{kind}1"/>'
                    rel = f'<Relationship Id="{kind}1" Type="{R[1:-1]}/{kind}" Target="{kind}1.xml"/>'
                    mime = f'application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml'
                    override = f'<Override PartName="/word/{kind}1.xml" ContentType="{mime}"/>'
                    parts['word/_rels/document.xml.rels'] = parts['word/_rels/document.xml.rels'].replace(
                        b'</Relationships>', rel.encode() + b'</Relationships>')
                    parts['[Content_Types].xml'] = parts['[Content_Types].xml'].replace(
                        b'</Types>', override.encode() + b'</Types>')
                    parts[f'word/{kind}1.xml'] = (f'<w:{tag} xmlns:w="{W[1:-1]}"><w:p>'.encode()
                                                  + field + f'</w:p></w:{tag}>'.encode())
                body = body.replace(b'<w:sectPr>', b'<w:sectPr>' + refs.encode())
            parts['word/document.xml'] = body.replace(b'</w:p>', cover + b'</w:p>', 1)
            with ZipFile(self.template, 'w') as z:
                for name, data in parts.items():
                    z.writestr(name, data)
            for mode in ('omml', 'latex'):
                with self.subTest(location=location, mode=mode):
                    r = self.fill('body.md', mode, '--strict')
                    self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
                    with ZipFile(self.out) as z:
                        result = ET.fromstring(z.read('docProps/core.xml'))
                    self.assertEqual(result.findtext(dc + 'title'), 'A & B')
                    self.assertEqual(result.findtext(dc + 'subject'), '申请类别')
                    self.assertEqual(result.findtext(dc + 'creator') or '', 'Alice' if location == 'header_footer' else '')
                    self.assertNotIn('private notes', ''.join(result.itertext()))

    def test_split_marker_and_relationships(self):
        # 加粗强制 Pandoc 将标记拆成三个 run。
        template = ('# 申请书\n\n[说明](https://example.org/cover)\n\n![](cover.png)\n\n'
                    '| 单位 | 申请人 |\n|---|---|\n| 学院 | 李明 |\n\n'
                    '1. 模板列表\n\n{{**正文**}}\n\n签字栏')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                r = self.convert(template, mode)
                self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
                with ZipFile(self.out) as z:
                    doc = ET.fromstring(z.read('word/document.xml'))
                    text = ''.join(doc.itertext()).replace('$$', '')
                    self.assertNotIn('{{', text)
                    self.assertEqual(''.join(text.split()),
                                     '申请书说明单位申请人学院李明模板列表研究方法见式（1）和数据。x=1（1）正文列表签字栏')
                    self.assertEqual(len(list(doc.iter(W + 'tbl'))), 1)
                    self.assertTrue(any(' REF eq_1 ' in n.get(W + 'instr', '') for n in doc.iter(W + 'fldSimple')))
                    rels = {n.get('Id'): n.get('Target') for n in ET.fromstring(z.read('word/_rels/document.xml.rels'))}
                    links = [rels[n.get(R + 'id')] for n in doc.iter(W + 'hyperlink')]
                    self.assertEqual(links, ['https://example.org/cover', 'https://example.org/data'])
                    images = [z.read('word/' + rels[n.get(R + 'embed')]) for n in doc.findall('.//{*}blip')]
                    self.assertEqual(images, [self.cover, self.data])
                    ids = {n.get(W + 'val') for n in doc.iter(W + 'numId')}
                    self.assertEqual(len(ids), 2)
                    nums = ET.fromstring(z.read('word/numbering.xml'))
                    self.assertTrue(ids <= {n.get(W + 'numId') for n in nums.iter(W + 'num')})

    def test_template_list_inherited_from_style_restarts_in_body(self):
        r = self.convert('1. 固定列表甲\n2. 固定列表乙\n\n{{正文}}', inherit_list=True)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        with ZipFile(self.out) as z:
            doc = ET.fromstring(z.read('word/document.xml'))
            styles = ET.fromstring(z.read('word/styles.xml'))
            nums = ET.fromstring(z.read('word/numbering.xml'))
        self.assertEqual(sum(n.get(W + 'val') == 'FixedList' for n in doc.iter(W + 'pStyle')), 2)
        fixed = next(s for s in styles.iter(W + 'style') if s.get(W + 'styleId') == 'FixedList')
        inherited = next(fixed.iter(W + 'numId')).get(W + 'val')
        direct = next(doc.iter(W + 'numId')).get(W + 'val')
        self.assertNotEqual(inherited, direct)
        self.assertTrue({inherited, direct} <= {n.get(W + 'numId') for n in nums.iter(W + 'num')})

    def test_template_without_pandoc_list_style(self):
        r = self.convert('{{正文}}', remove_style='Compact')
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        with ZipFile(self.out) as z:
            doc = ET.fromstring(z.read('word/document.xml'))
            styles = ET.fromstring(z.read('word/styles.xml'))
        ids = {n.get(W + 'styleId') for n in styles.iter(W + 'style')}
        items = [p for p in doc.iter(W + 'pPr') if p.find(W + 'numPr') is not None]
        self.assertEqual(len(items), 1)
        self.assertTrue(all(s.get(W + 'val') in ids for s in items[0].iter(W + 'pStyle')))

    def test_cover_page_break_before_first_block(self):
        template = ('```{=openxml}\n<w:p><w:r><w:t>封面</w:t></w:r></w:p>'
                    '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>{{正文}}</w:t></w:r></w:p>\n```')
        for text, style in [('正文', 'FirstParagraph'), ('# 标题', 'Heading1'),
                            ('| 甲 | 乙 |\n|---|---|\n| 一 | 二 |', None)]:
            with self.subTest(text=text):
                (self.work / 'insert.md').write_text(text, encoding='utf-8')
                r = self.convert(template, source='insert.md')
                self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
                with ZipFile(self.out) as z:
                    body = ET.fromstring(z.read('word/document.xml')).find(W + 'body')
                blocks = [n for n in body if n.tag in (W + 'p', W + 'tbl')]
                self.assertEqual(''.join(blocks[0].itertext()), '封面')
                self.assertEqual(len(list(body.iter(W + 'pageBreakBefore'))), 1)
                self.assertIsNotNone(blocks[1].find(W + 'pPr/' + W + 'pageBreakBefore'))
                if style:
                    self.assertEqual(blocks[1].find(W + 'pPr/' + W + 'pStyle').get(W + 'val'), style)
                else:
                    self.assertEqual(blocks[2].tag, W + 'tbl')

    def test_marker_inherits_page_break_unless_explicitly_disabled(self):
        styles = (b'<w:style w:type="paragraph" w:styleId="NewPage"><w:name w:val="New Page"/>'
                  b'<w:pPr><w:pageBreakBefore/></w:pPr></w:style>'
                  b'<w:style w:type="paragraph" w:styleId="BodyStart"><w:name w:val="Body Start"/>'
                  b'<w:basedOn w:val="NewPage"/></w:style>')
        (self.work / 'insert.md').write_text('正文', encoding='utf-8')
        for override, expected in [('', 1), ('<w:pageBreakBefore w:val="0"/>', 0)]:
            with self.subTest(override=override):
                template = ('封面\n\n```{=openxml}\n<w:p><w:pPr><w:pStyle w:val="BodyStart"/>'
                            + override + '</w:pPr><w:r><w:t>{{正文}}</w:t></w:r></w:p>\n```')
                r = self.convert(template, source='insert.md', extra_styles=styles)
                self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
                with ZipFile(self.out) as z:
                    doc = ET.fromstring(z.read('word/document.xml'))
                self.assertEqual(len(list(doc.iter(W + 'pageBreakBefore'))), expected)

    def test_manual_page_break_without_first_paragraph_style(self):
        template = ('```{=openxml}\n<w:p><w:r><w:t>封面</w:t></w:r></w:p>'
                    '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
                    '<w:p><w:pPr><w:pageBreakBefore w:val="0"/></w:pPr>'
                    '<w:r><w:t>{{正文}}</w:t></w:r></w:p>\n```')
        (self.work / 'insert.md').write_text('正文', encoding='utf-8')
        r = self.convert(template, remove_style='FirstParagraph', source='insert.md')
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        with ZipFile(self.out) as z:
            doc = ET.fromstring(z.read('word/document.xml'))
        self.assertEqual([br.get(W + 'type') for br in doc.iter(W + 'br')], ['page'])
        self.assertFalse(list(doc.iter(W + 'pageBreakBefore')))
        self.assertFalse(any(s.get(W + 'val') == 'FirstParagraph' for s in doc.iter(W + 'pStyle')))

    def test_invalid_template_never_replaces_previous_document(self):
        for template, reason in [('无标记', '{{正文}}'), ('封面{{正文}}', '{{正文}}'),
                                 ('{{正文}}\n\n{{正文}}', '{{正文}}'),
                                 ('{{正文}} $x$', '{{正文}}'),
                                 ('# 研究方法\n\n{{正文}}', '书签重名')]:
            with self.subTest(template=template):
                self.out.write_bytes(b'previous')
                r = self.convert(template)
                self.assertNotEqual(r.returncode, 0)
                self.assertIn(reason, r.stdout + r.stderr)
                self.assertEqual(self.out.read_bytes(), b'previous')


if __name__ == '__main__':
    unittest.main(verbosity=2)
