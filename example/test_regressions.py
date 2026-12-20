#!/usr/bin/env python3
"""真实 pandoc 转换回归；独立检查产物，而非只匹配「全部检查通过」。"""
from base64 import b64decode
import os
import re
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
import importlib.util
from unittest import mock
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = Path(__file__).with_name('fixtures')
PIXEL = b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/'
                  'x8AAwMCAO+aBwAAAABJRU5ErkJggg==')
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math'}
W = '{%s}' % NS['w']


def numbered_equations(tree):
    return [''.join(p.itertext()).replace('$$', '') for p in tree.findall('.//w:p', NS)
            if p.find('w:pPr/w:pStyle[@w:val="EquationNumbered"]', NS) is not None]


class ConversionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory(prefix='nsfc-regression-')
        cls.work = Path(cls.temp.name)
        # 缓存模板和产物均留在临时副本中，不污染工作区。
        cls.repo = cls.work / 'repo'
        cls.repo.mkdir()
        for p in ROOT.glob('*.py'):
            shutil.copy2(p, cls.repo / p.name)

    @classmethod
    def tearDownClass(cls):
        cls.temp.cleanup()

    def convert(self, name, mode='omml', text=None, success=True, number='all', reference=None,
                number_style='plain', options=()):
        src = FIXTURES / (name + '.md')
        if text is not None:
            src = self.work / (name + '.md')
            src.write_text(text, encoding='utf-8')
        out = self.work / ('%s-%s-%s.docx' % (name, mode, number))
        command = [sys.executable, str(self.repo / 'md2docx.py'), str(src), '-o', str(out),
                   '--assets', str(FIXTURES), '--math-mode', mode, '--number', number,
                   '--number-style', number_style]
        if reference:
            command += ['--reference', str(reference)]
        command.extend(options)
        result = subprocess.run(command,
            capture_output=True, text=True)
        log = result.stdout + result.stderr
        if success:
            self.assertEqual(result.returncode, 0, log)
        else:
            self.assertNotEqual(result.returncode, 0, log)
        with zipfile.ZipFile(out) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        return ET.fromstring(parts['word/document.xml']), parts, log

    def assert_verification_fails(self, src, parts, expected, *options):
        damaged = self.work / 'damaged.docx'
        with zipfile.ZipFile(damaged, 'w') as z:
            for key, value in parts.items():
                z.writestr(key, value)
        result = subprocess.run([sys.executable, str(self.repo / 'verify.py'), str(src),
                                 str(damaged), *options], capture_output=True, text=True)
        self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn(expected, result.stdout)

    def test_heading_links_survive_renumbering(self):
        text = ('[第一处](#图-7-分析) [第二处](#图-7-分析-1) [图 7 分析] '
                '[推导](#式7的推导) [附录](#图7) [外部](https://example.org/#other)\n\n'
                '[参见][图 7 分析] [式（7）的推导][] [查阅][附录]\n\n[附录]: https://example.org/extra\n\n'
                '# 图 7 分析\n\n图 7：实验结果\n\n## 图 7 分析\n\n'
                '式（7）的推导\n===========\n\n$$x=y \\tag{7}$$\n\n# 附录 {#图7}')
        expected = ['图-7-分析', '图-7-分析-1', '图-7-分析', '式7的推导', '图7', '图-7-分析', '式7的推导']
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, parts, _ = self.convert('headings', mode, text,
                                             options=('--number-captions', '--strict'))
                anchors = [n.get(W + 'anchor') for n in doc.iter(W + 'hyperlink') if n.get(W + 'anchor')]
                self.assertEqual(anchors, expected)
                names = {n.get(W + 'name') for n in doc.iter(W + 'bookmarkStart')}
                self.assertTrue(set(expected) <= names, names)
                self.assertIn('图 1 分析', ''.join(doc.itertext()))
                self.assertIn('式（1）的推导', ''.join(doc.itertext()))
                self.assertIn(b'https://example.org/#other', parts['word/_rels/document.xml.rels'])
                self.assertIn(b'https://example.org/extra', parts['word/_rels/document.xml.rels'])

    def test_formatted_heading_references_use_original_pandoc_keys(self):
        # 文字相同但加粗不同的两个标题有不同的隐式引用键，不能去掉格式后猜目标。
        text = ('[加粗][图 **7** 分析] [普通][图   7 分析] [图 **7** 分析][]\n\n'
                '# 图 7 分析\n\n# 图 **7** 分析\n\n图 7：结果\n\n'
                '~~~\n[图 7 分析]: https://example.org/ignored\n~~~')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, _, _ = self.convert('heading_keys', mode, text, options=('--number-captions', '--strict'))
                self.assertEqual([h.get(W + 'anchor') for h in doc.iter(W + 'hyperlink')],
                                 ['图-7-分析-1', '图-7-分析', '图-7-分析-1'])

    def test_internal_links_between_template_body_and_notes(self):
        template = self.work / 'links.docx'
        subprocess.run(['pandoc', '-f', 'markdown', '-o', str(template)], check=True,
                       input='# 封面 {#cover}\n\n[正文](#body)\n\n{{正文}}', encoding='utf-8')
        text = '# 正文 {#body}\n\n[封面](#cover)。详见注[^a]。\n\n[^a]: [正文](#body)。'
        doc, parts, _ = self.convert('cover', text=text, options=('--template', str(template), '--strict'))
        self.assertEqual([n.get(W + 'anchor') for n in doc.iter(W + 'hyperlink')], ['body', 'cover'])
        notes = ET.fromstring(parts['word/footnotes.xml'])
        self.assertEqual([n.get(W + 'anchor') for n in notes.iter(W + 'hyperlink')], ['body'])

    def test_dangling_anchor_warns_and_strict_preserves_outputs(self):
        text = '见[附录](#appendix)及注[^a]。\n\n[^a]: [数据](#data)。'
        _, _, log = self.convert('dangling', text=text)
        self.assertIn('注意: 文内链接找不到书签', log)
        out = self.work / 'dangling-omml-all.docx'
        previous = out.read_bytes()
        pdf = out.with_suffix('.pdf')
        pdf.write_bytes(b'previous pdf')
        _, _, log = self.convert('dangling', text='新稿。' + text, success=False, options=('--strict', '--pdf'))
        self.assertIn('文内链接找不到书签: appendix、data', log)
        self.assertEqual(out.read_bytes(), previous)
        self.assertEqual(pdf.read_bytes(), b'previous pdf')

    def test_duplicate_bookmark_warns_and_blocks_strict(self):
        text = '[甲](#group)\n\n# 甲组 {#group}\n\n# 乙组 {#group}'
        _, _, log = self.convert('duplicated', text=text)
        self.assertIn('注意: 书签名称重复', log)
        out = self.work / 'duplicated-omml-all.docx'
        previous = out.read_bytes()
        _, _, log = self.convert('duplicated', text='新稿' + text, success=False, options=('--strict',))
        self.assertIn('失败: 书签名称重复', log)
        self.assertIn('group', log)
        self.assertEqual(out.read_bytes(), previous)

    def test_picture_links_in_body_and_footnotes(self):
        text = ('[![](assets/plot.png) 详情](https://example.org/data#table) 见注[^a]。\n\n'
                '# 结果 {#results}\n\n[^a]: [![](assets/plot.png)](#results)')
        rel = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
        _, parts, _ = self.convert('picture_links', text=text, options=('--strict',))
        for part, target in [('document', 'https://example.org/data#table'), ('footnotes', '#results')]:
            doc = ET.fromstring(parts['word/' + part + '.xml'])
            rels = {n.get('Id'): n for n in ET.fromstring(parts['word/_rels/' + part + '.xml.rels'])}
            click = doc.find('.//{*}docPr/{*}hlinkClick')
            self.assertIsNotNone(click)
            relation = rels[click.get(rel + 'id')]
            self.assertTrue(relation.get('Type').endswith('/hyperlink'))
            self.assertEqual(relation.get('Target'), target)
            image = doc.find('.//{*}blip')
            self.assertTrue(rels[image.get(rel + 'embed')].get('Type').endswith('/image'))
            if part == 'document':
                label = next(link for link in doc.iter(W + 'hyperlink') if '详情' in ''.join(link.itertext()))
                self.assertEqual(label.get(rel + 'id'), click.get(rel + 'id'))

    def test_literal_ampersand_and_alignment(self):
        tree, _, _ = self.convert('literal_amp', text=(
            r'公司名称 $R\&D$ 和 $\text{R\&D}$。' + '\n\n' +
            r'$$\begin{aligned}R\&D&=x\\ a&=b\end{aligned}$$'))
        math = ''.join(e.text or '' for e in tree.findall('.//m:t', NS))
        self.assertEqual(math.count('R&D'), 3)
        self.assertEqual(len(tree.findall('.//m:aln', NS)), 2)

    def test_tex_delimiters_and_prose(self):
        text = (r'当 x<y 且 y>0 时，计算 \(\alpha + \beta\)，见式（8）。' '\n\n'
                '统计检验要求 p<α 且 z>0。当 x<y 或者 z>0 时成立。若 x<y 则 z>0。\n\n'
                r'\[\frac{a+b}{c}\]' '\n\n'
                '\\begin{equation}\n    R=x+1 \\tag{8}\n\\end{equation}\n\n'
                r'实验设备为 \textbf{高性能计算集群}，见 \cite{Li2026}。' '\n\n'
                r'代码 `\[z\]`，普通公式 $x<y$。<!-- \[ignored\] -->')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('tex_delimiters', mode, text=text)
                visible = ''.join(tree.itertext())
                self.assertIn('当 x<y 且 y>0 时', visible)
                self.assertIn('统计检验要求 p<α 且 z>0。当 x<y 或者 z>0 时成立。若 x<y 则 z>0。', visible)
                self.assertIn('见式（2）', visible)
                self.assertIn(r'\textbf{高性能计算集群}，见 \cite{Li2026}', visible)
                self.assertIn(r'\[z\]', visible)
                self.assertNotIn('ignored', visible)
                if mode == 'omml':
                    formulas = tree.findall('.//m:oMath', NS)
                    self.assertEqual([''.join(e.itertext()) for e in formulas],
                                     ['α+β', 'a+bc', 'R=x+1', 'x<y'])
                    self.assertIsNotNone(formulas[1].find('.//m:f', NS))
                else:
                    for value in (r'$\alpha + \beta$', r'$$\frac{a+b}{c}$$', '$$R=x+1$$', '$x<y$'):
                        self.assertIn(value, visible)

    def test_escaped_citations_do_not_consume_equation_numbers(self):
        text = (r'详见文献\[1\]和文献\[2\]。另见**文献**\[3-4\]、\[5\]\[6\]。'
                '\n\n' r'\[7\]' '\n\n' r'\[x\] \[8\]' '\n\n$$R=0$$')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('citations', mode, text=text)
                self.assertIn('详见文献[1]和文献[2]。另见文献[3-4]、[5][6]。', ''.join(tree.itertext()))
                self.assertEqual(numbered_equations(tree), ['7（1）', 'x（2）', '8（3）', 'R=0（4）'])

    def test_aligned_row_start_is_not_a_font_command(self):
        text = r'$$\begin{aligned}a&=1\\rm&=2\\\rm C&=3\end{aligned}$$'
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('aligned_rows', mode, text=text)
                if mode == 'omml':
                    rows = tree.findall('.//m:eqArr/m:e', NS)
                    self.assertEqual([''.join(row.itertext()) for row in rows], ['a=1', 'rm=2', 'C=3'])
                else:
                    self.assertIn(r'a&=1\\rm&=2\\\mathrm{C}&=3', ''.join(tree.itertext()))

    def test_macros_and_adjacent_parenthesized_math(self):
        text = (r'\newcommand{\R}{\mathbb{R}}' '\n\n'
                r'当 x<y且y>0，设 \(x\)2 个，\(y\)\(z\)，且 $x\in\R$。')
        tree, _, _ = self.convert('macros_and_parens', text=text)
        self.assertIn('当 x<y且y>0，设 x2 个，yz，且 x∈R。', ''.join(tree.itertext()))
        self.assertEqual(len(tree.findall('.//m:oMath', NS)), 4)
        self.assertNotIn('newcommand', ''.join(tree.itertext()))

    def test_missing_pictures_after_display_and_in_groups(self):
        text = ('内文 $$x=1$$ 见 ![[甲.png]] 末尾。\n\n'
                '![[a.png]] ![[b.png]] ![[a.png]]\n\n'
                '$$y=2$$![[丙 & A--B（图）.png]]\n')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, log = self.convert('missing_pictures', mode, text=text)
                visible = ''.join(tree.itertext())
                self.assertIn('见 ［待插入图片：甲.png］ 末尾。', visible)
                self.assertEqual(re.findall(r'［待插入图片：([^］]+)］', visible),
                                 ['甲.png', 'a.png', 'b.png', 'a.png', '丙 & A--B（图）.png'])
                self.assertEqual(len(tree.findall('.//w:highlight', NS)), 5)
                self.assertIn('缺图占位 5 处', log)

    def test_verifier_checks_each_missing_filename(self):
        src = self.work / 'missing_names.md'
        _, parts, _ = self.convert(src.stem, text='![[a.png]] ![[b.png]]')
        prepared = src.with_suffix('.pre.md')
        subprocess.run([sys.executable, str(self.repo / 'pre.py'), str(src), str(prepared)],
                       check=True, capture_output=True)
        parts['word/document.xml'] = parts['word/document.xml'].replace(b'b.png', b'a.png')
        self.assert_verification_fails(src, parts, '缺图占位', '--prepared-md', str(prepared))

    def test_list_items_with_equations_keep_one_number_each(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('list_items', mode, text=(
                    '1. $$x=1$$\n2. $$y=2$$\n3. 结论。\n4. 前文 $$z=3$$ 后文。\n'))
                # Pandoc 还会为续行分配一个无序号的 numId。以普通列表项为对照。
                items = {''.join(p.itertext()).strip(): n.get(W + 'val')
                         for p in tree.findall('.//w:p', NS)
                         for n in p.findall('w:pPr/w:numPr/w:numId', NS)}
                labels = [t for t in items if items[t] == items['结论。']]
                self.assertEqual([t.strip('$')[:3] for t in labels], ['x=1', 'y=2', '结论。', '前文'])

    def test_reference_lists_and_non_references(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, log = self.convert('reference_list', mode, text=(
                    '采用以下两种方式（1）仿真，（2）实测。模式（7）和形式（8）。\n\n'
                    '由式（7）、（8）和（9）得出结论，另见公式(1)及（99）。\n\n'
                    '$$x=1 \\tag{7}$$\n\n$$x=2 \\tag{1}$$\n\n'
                    '$$x=3 \\tag{8}$$\n\n$$x=4 \\tag{9}$$\n'))
                text = ''.join(tree.itertext())
                self.assertIn('采用以下两种方式（1）仿真，（2）实测。模式（7）和形式（8）。', text)
                self.assertIn('由式（1）、（3）和（4）得出结论，另见公式（2）及（99）。', text)
                self.assertIn('式（99）', log)
                refs = [f.get(W + 'instr').split()[1] for f in tree.findall('.//w:fldSimple', NS)
                        if ' REF ' in f.get(W + 'instr', '')]
                self.assertEqual(refs, ['eq_1', 'eq_3', 'eq_4', 'eq_2'])

    def test_bold_equation_reference_groups(self):
        text = ('由式（__7__）、（__8__）和（9）可知。另见式 __（8）__ 及（**7**）。\n\n'
                '**式（7）**、**（9）** 与 __（8）__ 对照。\n\n'
                '代码 `式（__7__）`，见[式（__7__）](https://example.org/7)。\n\n'
                '$$a=1 \\tag{7}$$\n\n$$b=2 \\tag{8}$$\n\n$$c=3 \\tag{9}$$')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, _, _ = self.convert('bold_refs', mode, text=text, options=['--strict'])
                visible = ''.join(doc.itertext())
                self.assertIn('由式（1）、（2）和（3）可知。另见式 （2） 及（1）。', visible)
                self.assertIn('式（1）、（3） 与 （2） 对照。', visible)
                self.assertIn('代码 式（__7__），见式（7）。', visible)
                self.assertEqual(''.join(next(doc.iter(W + 'hyperlink')).itertext()), '式（7）')
                fields = [f for f in doc.iter(W + 'fldSimple') if ' REF ' in f.get(W + 'instr', '')]
                self.assertEqual([f.get(W + 'instr').split()[1] for f in fields],
                                 ['eq_1', 'eq_2', 'eq_3', 'eq_2', 'eq_1', 'eq_1', 'eq_3', 'eq_2'])
                self.assertEqual([f.find('.//w:b', NS) is not None for f in fields],
                                 [True, True, False, True, True, True, True, True])
        _, _, log = self.convert('bold_refs', text=text.replace('（__8__）', '（__99__）'),
                                 success=False, options=['--strict'])
        self.assertIn('式（__99__）', log)

    def test_chapter_numbers_and_reference_targets(self):
        text = ('# 1 引言\n\n$$a=0$$\n\n# 第2章 方法\n\n$$x=1$$\n\n'
                '$$y=2 \\tag{2-1}$$\n\n# 第三章 结果\n\n$$z=3 \\tag{3-9}$$\n\n'
                '根据式（2-1）和（3-9）可知。另见式**（2-1）**、式（**3-9**）。\n\n'
                '由式（2.7）、（**2.8**）和（7a）可知。\n\n'
                '$$b=4 \\tag{2.7}$$\n\n$$c=5 \\tag{2.8}$$\n\n$$d=6 \\tag{7a}$$')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('chapters', mode, text=text, number_style='chapter', options=['--strict'])
                self.assertEqual(numbered_equations(tree),
                                 ['a=0（1-1）', 'x=1（2-1）', 'y=2（2-2）', 'z=3（3-1）',
                                  'b=4（3-2）', 'c=5（3-3）', 'd=6（3-4）'])
                self.assertIn('根据式（2-2）和（3-1）可知。另见式（2-2）、式（3-1）。', ''.join(tree.itertext()))
                self.assertIn('由式（3-2）、（3-3）和（3-4）可知。', ''.join(tree.itertext()))
                refs = [f.get(W + 'instr').split()[1] for f in tree.findall('.//w:fldSimple', NS)
                        if ' REF ' in f.get(W + 'instr', '')]
                self.assertEqual(refs, ['eq_3', 'eq_4', 'eq_3', 'eq_4', 'eq_5', 'eq_6', 'eq_7'])

    def test_chapter_numbering_uses_visible_level_one_headings(self):
        text = ('# 第一章 引言\n\n$$a=0$$\n\n::: {#details}\n\n# **第二章 方法** [@size]\n\n'
                '由式（7）可知。\n\n$$b=1 \\tag{7}$$\n\n:::\n\n'
                '第三章 结果\n==========\n\n$$c=2$$\n\n'
                '第四章 小节\n----------\n\n~~~\n# 第五章 示例\n~~~\n\n'
                '$$d=3 \\tag{9}$$\n\n另见式（9）。')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, _, _ = self.convert('chapter_headings', mode, text=text, number_style='chapter',
                                         options=['--strict', '--bibliography', str(ROOT / 'example/refs.bib')])
                self.assertEqual(numbered_equations(doc),
                                 ['a=0（1-1）', 'b=1（2-1）', 'c=2（3-1）', 'd=3（3-2）'])
                refs = [(f.get(W + 'instr').split()[1], ''.join(f.itertext()))
                        for f in doc.iter(W + 'fldSimple') if ' REF ' in f.get(W + 'instr')]
                self.assertEqual(refs, [('eq_2', '2-1'), ('eq_4', '3-2')])

    def test_reference_literals_and_ambiguous_tags(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, parts, log = self.convert('reference_literals', mode, text=(
                    r'代码 `式（7）`、$\text{式（7）}$ 和 [链接](https://example.com/式（7）)。'
                    '\n\n见式（6）及（7）。\n\n'
                    '$$a \\tag{6}$$\n\n$$b \\tag{6}$$\n\n$$c \\tag{7}$$\n'))
                self.assertIn('见式（6）及（3）。', ''.join(tree.itertext()))
                self.assertIn('重复', log)
                rels = ET.fromstring(parts['word/_rels/document.xml.rels'])
                self.assertTrue(any(e.get('Target') == 'https://example.com/式（7）' for e in rels))
                self.assertEqual(''.join(tree.itertext()).count('式（7）'), 2)

    def test_equation_labels_with_numeric_tags_and_forward_references(self):
        text = (r'# 第三章 方法' '\n\n'
                r'由式\eqref{eq:能量_i}和式（7）得出结果，编号为\ref{eq:能量_i}。见式\eqref{eq:b}。'
                '\n\n' r'$$z=0$$' '\n\n'
                r'\begin{equation}E=mc^2 \label{eq:能量_i} \tag{7}\end{equation}' '\n\n'
                r'\[b=1 \label{eq:b}\]' '\n\n' r'代码 `\ref{ignored}`，正文[^1]。' '\n\n'
                r'[^1]: 参考式\eqref{eq:b}。')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, parts, _ = self.convert('labels', mode, text=text, number='tag',
                                              number_style='chapter', options=['--strict'])
                visible = ''.join(tree.itertext())
                self.assertIn('由式（3-1）和式（3-1）得出结果，编号为3-1。见式（3-2）。', visible)
                self.assertIn(r'代码 \ref{ignored}', visible)
                self.assertNotIn(r'\label', visible)
                refs = [n.get(W + 'instr').split()[1] for n in tree.iter(W + 'fldSimple')]
                self.assertEqual(refs, ['eq_1', 'eq_1', 'eq_1', 'eq_2'])
                note = ET.fromstring(parts['word/footnotes.xml'])
                self.assertIn('参考式（3-2）。', ''.join(note.itertext()))
                self.assertIn(' REF eq_2 ', note.find('.//w:fldSimple', NS).get(W + 'instr'))

    def test_strict_and_draft_outputs(self):
        text = (r'见式（99）、\eqref{eq:missing} 和 \ref{dup}。' '\n\n'
                r'$$x=1\label{dup}$$' '\n\n' r'$$x=2\label{dup}$$'
                '\n\n![[missing.png]]\n\n【图占位2：方法】')
        tree, _, log = self.convert('draft', text=text)
        self.assertIn(r'见式（99）、\eqref{eq:missing} 和 \ref{dup}。', ''.join(tree.itertext()))
        self.assertIn('交稿前仍需处理', log)
        out = self.work / 'draft-omml-all.docx'
        pdf = out.with_suffix('.pdf')
        pdf.write_bytes(b'old preview')
        previous = out.read_bytes()
        _, _, log = self.convert('draft', text=text, success=False, options=['--strict', '--pdf'])
        for issue in ('缺图 1 处', '图占位 1 处', '未解析的公式引用 2 处', '重复公式标签 1 处'):
            self.assertIn(issue, log)
        self.assertEqual(out.read_bytes(), previous)
        self.assertEqual(pdf.read_bytes(), b'old preview')
        self.convert('draft', text=r'字面量 `式（99） ![[图.png]] 【图占位】 \ref{a}`。',
                     options=['--strict'])

    def test_unnumbered_label_preserves_literal_reference(self):
        text = r'式\eqref{energy}。' '\n\n' r'$$x=1 \label{energy}$$'
        tree, _, _ = self.convert('labels_none', text=text, number='none')
        self.assertIn(r'式\eqref{energy}', ''.join(tree.itertext()))
        self.assertFalse(list(tree.iter(W + 'fldSimple')))

    def test_obsidian_image_dimensions(self):
        text = ('![[assets/plot.png|80]]\n\n![[assets/plot.png|240]]\n\n'
                '![[assets/plot.png|120x90]]\n\n![[assets/plot.png|别名]]')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, _, _ = self.convert('wiki_size', mode, text=text, options=['--strict'])
                extents = [(int(t.get('cx')), int(t.get('cy'))) for t in doc.findall('.//{*}extent')]
                # 96 dpi 下每像素 9525 EMU，原图宽高比为 2:1。
                self.assertEqual(extents[:3], [(80*9525, 40*9525), (240*9525, 120*9525),
                                                (120*9525, 90*9525)])
                self.assertEqual(len(extents), 4)

    def test_new_input_files_cannot_be_overwritten(self):
        src = self.work / 'collision.md'
        src.write_text('正文', encoding='utf-8')
        for option in ('--bibliography', '--csl', '--template'):
            with self.subTest(option=option):
                original = self.work / (option[2:] + '.docx')
                original.write_bytes(b'keep this file')
                cmd = [sys.executable, str(self.repo / 'md2docx.py'), str(src), option, str(original),
                       '-o', str(original)]
                if option == '--csl':
                    cmd += ['--bibliography', str(src)]
                result = subprocess.run(cmd, capture_output=True, text=True)
                self.assertNotEqual(result.returncode, 0)
                self.assertIn('路径冲突', result.stderr)
                self.assertEqual(original.read_bytes(), b'keep this file')

    def test_output_cannot_replace_source_or_reference(self):
        src = self.work / '申请书.md'
        ref = src.with_suffix('.docx')
        original = '正文。'.encode('utf-8')
        template = subprocess.check_output(['pandoc', '--print-default-data-file', 'reference.docx'])
        for args in (['-o', str(self.repo / '..' / src.name)], ['--reference', str(ref)],
                     ['--pdf', '-o', str(self.work / 'same.PDF')]):
            with self.subTest(args=args):
                src.write_bytes(original)
                ref.write_bytes(template)
                result = subprocess.run([sys.executable, str(self.repo / 'md2docx.py'), str(src), *args],
                                        capture_output=True, text=True)
                self.assertNotEqual(result.returncode, 0)
                self.assertIn('路径冲突', result.stderr)
                self.assertEqual(src.read_bytes(), original)
                self.assertEqual(ref.read_bytes(), template)
                self.assertFalse((self.work / 'same.PDF').exists())

    def test_custom_reference_preserves_styles_and_supplies_missing_ones(self):
        ref = self.work / 'custom.docx'
        original = subprocess.check_output(['pandoc', '--print-default-data-file', 'reference.docx'])
        ref.write_bytes(original)
        _, parts, _ = self.convert('custom', text='$$x=1$$', reference=ref)
        self.assertEqual(ref.read_bytes(), original)
        styles = ET.fromstring(parts['word/styles.xml'])
        numbered = styles.find('./w:style[@w:styleId="EquationNumbered"]', NS)
        self.assertIsNotNone(numbered)
        self.assertEqual(numbered.get(W + 'type'), 'paragraph')
        # 模板已有的自定义样式保留，另两种用到的样式按需补齐。
        with zipfile.ZipFile(ref, 'w') as z:
            for key, data in parts.items():
                if key == 'word/styles.xml':
                    data = data.replace(b'w:val="Equation Numbered"', b'w:val="My Equation"')
                z.writestr(key, data)
        original = ref.read_bytes()
        _, parts, _ = self.convert('custom', 'latex', text='$$x=1 \\tag{1}$$\n\n$$y=2$$',
                                   number='tag', reference=ref)
        self.assertEqual(ref.read_bytes(), original)
        styles = ET.fromstring(parts['word/styles.xml'])
        for sid, name, kind in [('EquationNumbered', 'My Equation', 'paragraph'),
                                ('EquationPara', 'Equation Para', 'paragraph'),
                                ('MathSource', 'MathSource', 'character')]:
            matches = styles.findall('./w:style[@w:styleId="%s"]' % sid, NS)
            self.assertEqual(len(matches), 1, sid)
            self.assertEqual(matches[0].get(W + 'type'), kind)
            self.assertEqual(matches[0].find('w:name', NS).get(W + 'val'), name)
        # VBA 按名称查找 MathSource，不能接受同 ID 但名称不同的字符样式。
        with zipfile.ZipFile(ref, 'w') as z:
            for key, data in parts.items():
                if key == 'word/styles.xml':
                    data = data.replace(b'w:val="MathSource"', b'w:val="Other Name"')
                z.writestr(key, data)
        _, previous, log = self.convert('custom', 'latex', text='$x$', number='tag',
                                        reference=ref, success=False)
        self.assertIn('MathSource', log)
        self.assertEqual(previous, parts)

    def test_range_reference_targets(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('range_refs', mode)
                self.assertIn('式（2）—（3）', ''.join(tree.itertext()))
                refs = [e.get(W + 'instr').strip() for e in tree.findall('.//w:fldSimple', NS)
                        if ' REF ' in e.get(W + 'instr', '')]
                self.assertEqual(refs, ['REF eq_2 \\h', 'REF eq_3 \\h'])

    def test_image_and_formula_preserve_drawing(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('image_and_math_latex', mode)
                self.assertEqual(len(tree.findall('.//w:drawing', NS)), 1)

    def test_wiki_subdirectory(self):
        tree, _, _ = self.convert('wiki_subpath')
        self.assertEqual(len(tree.findall('.//w:drawing', NS)), 1)
        self.assertNotIn('待插入', ''.join(tree.itertext()))
        # verify.py 的原有独立调用方式仍可使用，无需提供预处理中间文件。
        result = subprocess.run([sys.executable, str(self.repo / 'verify.py'),
                                 str(FIXTURES / 'wiki_subpath.md'),
                                 str(self.work / 'wiki_subpath-omml-all.docx')],
                                capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    def test_wiki_filenames_are_literal(self):
        target = (FIXTURES / 'assets/plot.png').read_bytes()
        for literal, decoded in [('x%20a.png', 'x a.png'), ('x&amp;b.png', 'x&b.png')]:
            (self.work / literal).write_bytes(target)
            (self.work / decoded).write_bytes(PIXEL)
            for mode in ('omml', 'latex'):
                with self.subTest(mode=mode, filename=literal):
                    _, parts, _ = self.convert('wiki_literal', mode, text='![[%s]]' % literal)
                    media = [data for path, data in parts.items() if path.startswith('word/media/')]
                    self.assertEqual(media, [target])

    def test_ambiguous_images_protect_submission(self):
        assets = self.work / 'curves'
        current, old = assets / 'final/curve.png', assets / 'archive/curve.png'
        current.parent.mkdir(parents=True)
        target = (FIXTURES / 'assets/plot.png').read_bytes()
        current.write_bytes(target)
        opts = ['--assets', str(assets)]
        text = '![[curve.png|80]]'
        self.convert('curve', text=text, options=opts + ['--strict'])
        out = self.work / 'curve-omml-all.docx'
        previous = out.read_bytes()
        pdf = out.with_suffix('.pdf')
        pdf.write_bytes(b'previous PDF')
        old.parent.mkdir()
        old.write_bytes(PIXEL)
        roots = ['--assets', str(current.parent), str(old.parent)]
        for image, paths in [(text, opts), ('![](curve.png)', roots)]:
            _, _, log = self.convert('curve', text=image, options=paths + ['--strict', '--pdf'], success=False)
            for value in ('同名图片', str(current), str(old)):
                self.assertIn(value, log)
            self.assertEqual(out.read_bytes(), previous)
            self.assertEqual(pdf.read_bytes(), b'previous PDF')

        _, parts, log = self.convert('curve', text='![](curve.png)', options=roots)
        self.assertIn('草稿选用 ' + str(current), log)
        self.assertEqual([v for k, v in parts.items() if k.startswith('word/media/')], [target])

        # 即使附件根目录直接命中，也提示递归候选；草稿保留原有的根目录优先级。
        _, parts, log = self.convert('curve', text=text, options=opts + [str(current.parent)])
        self.assertIn('草稿选用 ' + str(current), log)
        self.assertIn(str(old), log)
        self.assertEqual([v for k, v in parts.items() if k.startswith('word/media/')], [target])
        _, parts, _ = self.convert('curve', text='![[final/curve.png]]', options=opts + ['--strict'])
        self.assertEqual([v for k, v in parts.items() if k.startswith('word/media/')], [target])
        (self.work / 'curve.png').write_bytes(PIXEL)
        doc, parts, _ = self.convert('curve', text=text + ' ![](curve.png)', options=roots + ['--strict'])
        self.assertEqual(len(doc.findall('.//w:drawing', NS)), 2)
        self.assertEqual({v for k, v in parts.items() if k.startswith('word/media/')}, {PIXEL})

    def test_overlapping_wiki_roots_and_hard_links_are_one_file(self):
        assets = self.work / 'overlap'
        first, second = assets / 'one/shared.png', assets / 'two/shared.png'
        first.parent.mkdir(parents=True)
        second.parent.mkdir()
        first.write_bytes(PIXEL)
        os.link(first, second)
        doc, _, _ = self.convert('shared', text='![[shared.png]]\n\n![[shared.png|80]]\n\n![](shared.png)',
                                 options=['--assets', str(assets), str(assets), str(first.parent),
                                          str(second.parent), '--strict'])
        self.assertEqual(len(doc.findall('.//w:drawing', NS)), 3)

    def test_note_image_relationship_and_content(self):
        src = self.work / 'note_image.md'
        image = (FIXTURES / 'assets/plot.png').read_bytes()
        (self.work / 'note.png').write_bytes(image)
        _, parts, _ = self.convert(src.stem, text='正文[^1]。\n\n[^1]: ![[note.png]]')
        note = ET.fromstring(parts['word/footnotes.xml'])
        rels = ET.fromstring(parts['word/_rels/footnotes.xml.rels'])
        rid = note.find('.//{*}blip').get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
        filename = 'word/' + next(r.get('Target') for r in rels if r.get('Id') == rid)
        self.assertEqual(parts[filename], image)
        # 保留图片数量和关系，替换实际媒体文件。
        report = src.with_suffix('.json')
        subprocess.run([sys.executable, str(self.repo / 'pre.py'), str(src),
                        str(src.with_suffix('.pre.md')), '--report', str(report)],
                       check=True, capture_output=True)
        parts[filename] = b'wrong picture'
        self.assert_verification_fails(src, parts, '嵌入图片与原图不符', '--pre-report', str(report))

    def test_display_math_in_table(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('table_display', mode)
                self.assertEqual(len(tree.findall('.//w:tbl', NS)), 1)
                cells = tree.findall('.//w:tc', NS)
                self.assertEqual(len(cells), 4)
                self.assertIn('（1）', ''.join(cells[-1].itertext()))
                self.assertNotIn('⟦', ''.join(tree.itertext()))

    def test_quote_formula(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('quote_display', mode)
                if mode == 'omml':
                    self.assertEqual(''.join(e.text or '' for e in tree.findall('.//m:t', NS)), 'x+1=2')
                else:
                    self.assertIn('$$x+1=2$$', ''.join(tree.itertext()))

    def test_display_after_inline_code_or_comment(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('inline_code_math', mode)
                if mode == 'omml':
                    self.assertEqual(''.join(e.text or '' for e in tree.findall('.//m:t', NS)),
                                     'x=1y=2z=3w=4')
                else:
                    for expression in ('x=1', 'y=2', 'z=3', 'w=4'):
                        self.assertIn('$$' + expression + '$$', ''.join(tree.itertext()))
                for num in range(1, 5):
                    self.assertIn('（%d）' % num, ''.join(tree.itertext()))

    def test_footnote_and_link_content(self):
        tree, parts, _ = self.convert('footnote')
        self.assertEqual(len(tree.findall('.//w:footnoteReference', NS)), 1)
        notes = ET.fromstring(parts['word/footnotes.xml'])
        self.assertIn('注释内容', ''.join(notes.itertext()))
        _, parts, _ = self.convert('link_destination')
        rels = ET.fromstring(parts['word/_rels/document.xml.rels'])
        self.assertTrue(any(e.get('Target') == 'https://example.com/中文路径' for e in rels))

    def test_figure_placeholder_after_link_and_note(self):
        text = ('参见[原始数据](https://example.org/data)[^1]。\n'
                '【图占位1：系统框架图】\n\n[^1]: N=300, p=0.003.')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('figure_note', mode, text=text)
                self.assertEqual(len(tree.findall('.//w:footnoteReference', NS)), 1)
                self.assertEqual([''.join(e.itertext()) for e in tree.findall('.//w:hyperlink', NS)],
                                 ['原始数据'])
                highlighted = [''.join(r.itertext()) for r in tree.findall('.//w:r', NS)
                               if r.find('w:rPr/w:highlight', NS) is not None]
                self.assertEqual(highlighted, ['［图占位1：系统框架图］'])

    def test_figure_placeholder_keeps_inline_content_and_adjacent_captions(self):
        tree, _, _ = self.convert('figure_parts', text=(
            '![单图题注](assets/plot.png)\n【图占位1：原图】\n'
            '见[数据](https://example.org/data)【图占位2：细节】和 $x$。\n\n'
            '![行内说明](assets/plot.png) ![[assets/plot.png]]'))
        paragraphs = [''.join(p.itertext()).strip() for p in tree.findall('.//w:p', NS)]
        self.assertEqual([p for p in paragraphs if p],
                         ['单图题注', '［图占位1：原图］', '见数据［图占位2：细节］和 x。'])
        self.assertEqual(len(tree.findall('.//w:drawing', NS)), 3)
        self.assertEqual(len(tree.findall('.//w:hyperlink', NS)), 1)

    def test_comments_do_not_consume_equation_numbers(self):
        tree, _, _ = self.convert('comment_math')
        self.assertIn('y=1（1）', ''.join(tree.itertext()))
        self.assertEqual(len(tree.findall('.//m:oMath', NS)), 1)
        tree, _, _ = self.convert('tex_comment_tag', number='tag', text=(
            '$$\nx=1 % \\tag{9}\n$$\n'))
        self.assertFalse(tree.findall('.//w:bookmarkStart', NS))

    def test_indented_code_remains_literal(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('indented_code', mode)
                self.assertIn('print("$x$")', ''.join(tree.itertext()))
                self.assertEqual(len(tree.findall('.//m:oMath', NS)), 0)

    def test_list_math_and_tex_comments(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, _, _ = self.convert('list_math', mode, text=(
                    '1. 推导\n\n    $$\n    x=1 % 注释不会吞掉下一行\n'
                    '    +2\n    $$\n\n2. 结论\n'))
                if mode == 'omml':
                    self.assertEqual(''.join(e.text or '' for e in tree.findall('.//m:t', NS)), 'x=1+2')
                self.assertIn('（1）', ''.join(tree.itertext()))

    def test_long_equation_content_is_preserved(self):
        tree, _, _ = self.convert('long_equation')
        formulas = tree.findall('.//m:oMath', NS)
        self.assertEqual(len(formulas), 2)
        formula = formulas[-1]
        self.assertEqual(len(formula.findall('.//m:sSub', NS)), 20)
        self.assertEqual(len(formula.findall('.//m:sSup', NS)), 20)
        self.assertIsNone(formulas[0].find('m:eqArr', NS))
        rows = formula.findall('m:eqArr/m:e', NS)
        self.assertGreater(len(rows), 1)
        # 比对完整字符序列，换行不得增删运算符或改变项的顺序。
        expected = 'y=' + '+'.join('a%dx%d' % (i, i) for i in range(1, 21))
        self.assertEqual(''.join(t.text or '' for t in formula.findall('.//m:t', NS)), expected)
        for row in rows[1:]:
            self.assertTrue(''.join(row.itertext()).startswith('+'))
        self.assertEqual(len([b for b in tree.findall('.//w:bookmarkStart', NS)
                              if b.get(W + 'name', '').startswith('eq_')]), 2)
        self.assertEqual(len(tree.findall('.//w:tbl', NS)), 0)

    def test_narrow_page_and_table_equation_width(self):
        _, parts, _ = self.convert('long_equation')
        reference = self.work / 'narrow-reference.docx'
        parts['word/document.xml'] = re.sub(rb'w:w="11906"', b'w:w="8500"', parts['word/document.xml'])
        with zipfile.ZipFile(reference, 'w') as z:
            for name, data in parts.items():
                z.writestr(name, data)
        narrow, _, _ = self.convert('long_equation', reference=reference)
        normal, _, _ = self.convert('long_equation')
        self.assertGreater(len(narrow.findall('.//m:eqArr/m:e', NS)),
                           len(normal.findall('.//m:eqArr/m:e', NS)))
        expr = '+'.join('a_{%d}x^{%d}' % (i, i) for i in range(1, 9))
        table, _, _ = self.convert('long_table', text='| Model | Formula |\n|---|---|\n| A | $$y=' + expr + '$$ |\n')
        self.assertGreater(len(table.findall('.//w:tc//m:eqArr/m:e', NS)), 1)
        tabs = table.findall('.//w:tc//w:tab[@w:val="right"]', NS)
        self.assertTrue(tabs)
        self.assertLess(int(tabs[0].get(W + 'pos')), 8312)

    def test_wrapping_preserves_fractions_and_inline_math(self):
        expr = '+'.join(r'\frac{a_{%d}}{\sqrt{x_{%d}+1}}' % (i, i) for i in range(1, 13))
        tree, _, _ = self.convert('long_fractions', text='Inline $x+1$.\n\n$$y=' + expr + '$$\n', number='none')
        self.assertEqual(len(tree.findall('.//m:f', NS)), 12)
        self.assertEqual(len(tree.findall('.//m:rad', NS)), 12)
        self.assertGreater(len(tree.findall('.//m:eqArr/m:e', NS)), 1)
        self.assertFalse(tree.findall('.//m:f//m:eqArr', NS))
        self.assertFalse(tree.findall('.//m:rad//m:eqArr', NS))
        self.assertIsNone(tree.findall('.//m:oMath', NS)[0].find('m:eqArr', NS))

    def test_unbreakable_equation_fails_without_overwriting_output(self):
        src = self.work / 'unbreakable.md'
        src.write_text('$$\\text{' + 'M' * 200 + '}$$\n', encoding='utf-8')
        out = self.work / 'existing.docx'
        out.write_bytes(b'previous result')
        result = subprocess.run([sys.executable, str(self.repo / 'md2docx.py'),
                                 str(src), '-o', str(out)], capture_output=True, text=True)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn('无法安全自动换行', result.stdout + result.stderr)
        self.assertEqual(out.read_bytes(), b'previous result')

    def test_boxed_group_and_scripts_keep_native_structure(self):
        tree, _, _ = self.convert('boxed_scripts', text=(
            r'Inline $\boxed{a+b}_{i}$.' + '\n\n' + r'$$y=\boxed{x+1}^2$$'))
        self.assertEqual(len(tree.findall('.//m:borderBox', NS)), 2)
        self.assertEqual(''.join(tree.find('.//m:sSup/m:e/m:borderBox/m:e', NS).itertext()), 'x+1')
        self.assertEqual(''.join(tree.find('.//m:sSub/m:e/m:borderBox/m:e', NS).itertext()), 'a+b')
        self.assertFalse(tree.findall('.//w:pBdr', NS))

    def test_unnumbered_box_preserves_tail_and_image(self):
        for number in ('none', 'tag'):
            with self.subTest(number=number):
                tree, _, _ = self.convert('box_tail', number=number, text=(
                    r'$$\boxed{x=1}$$ KEEP_THIS_TEXT 123. ' +
                    '![](<%s>)\n' % (FIXTURES / 'assets/plot.png')))
                self.assertIn('KEEP_THIS_TEXT 123.', ''.join(tree.itertext()))
                self.assertEqual(len(tree.findall('.//w:drawing', NS)), 1)
                self.assertEqual(len(tree.findall('.//m:borderBox', NS)), 1)

    def test_latex_split_preserves_links_and_reference_fields(self):
        tree, _, _ = self.convert('mixed_links', 'latex', text=(
            '[前文](https://example.com/before) 见式（7） $$x=1 \\tag{7}$$ '
            '[后文](https://example.com/after)\n'))
        self.assertEqual(len(tree.findall('.//w:hyperlink', NS)), 2)
        self.assertTrue(any(' REF eq_1 ' in f.get(W + 'instr', '')
                            for f in tree.findall('.//w:fldSimple', NS)))

    def test_failed_verification_preserves_old_output(self):
        self.convert('atomic_output', text='Original good document.\n')
        output = self.work / 'atomic_output-omml-all.docx'
        previous = output.read_bytes()
        _, _, log = self.convert('atomic_output', text=r'Unsupported $\ce{H2O}$.', success=False)
        self.assertIn('行内公式数量不符', log)
        self.assertEqual(output.read_bytes(), previous)
        output.unlink()
        src = self.work / 'atomic_output.md'
        result = subprocess.run([sys.executable, str(self.repo / 'md2docx.py'),
                                 str(src), '-o', str(output)], capture_output=True, text=True)
        self.assertNotEqual(result.returncode, 0)
        self.assertFalse(output.exists())
        self.assertFalse(list(self.work.glob('.md2docx-*.docx')))

    def test_tall_equations_fail_without_publishing(self):
        expressions = [
            'y=' + '+'.join('a_{%d}x^{%d}' % (i, i) for i in range(1, 201)),
            r'\begin{aligned}' + r'\\'.join('x=1' for _ in range(80)) + r'\end{aligned}',
        ]
        for expression in expressions:
            with self.subTest(expression=expression[:30]):
                src, out = self.work / 'tall.md', self.work / 'tall.docx'
                src.write_text('$$' + expression + '$$\n', encoding='utf-8')
                out.write_bytes(b'previous result')
                result = subprocess.run([sys.executable, str(self.repo / 'md2docx.py'),
                                         str(src), '-o', str(out)], capture_output=True, text=True)
                self.assertNotEqual(result.returncode, 0)
                self.assertIn('公式高度超过', result.stdout + result.stderr)
                self.assertEqual(out.read_bytes(), b'previous result')

    def test_pdf_export_never_reuses_stale_output(self):
        spec = importlib.util.spec_from_file_location('pdf_cli', self.repo / 'md2docx.py')
        cli = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cli)
        docx, pdf = self.work / 'preview.docx', self.work / 'preview.pdf'
        docx.write_bytes(b'docx input')
        pdf.write_bytes(b'old preview')
        # 故障注入：退出失败、成功但无输出、零字节输出均不得引用旧 PDF。
        for mode in ('failed', 'missing', 'empty', 'success'):
            with self.subTest(mode=mode):
                def render(command, **kwargs):
                    folder = Path(command[command.index('--outdir') + 1])
                    self.assertNotEqual(folder, pdf.parent)
                    if mode in ('empty', 'success'):
                        (folder / pdf.name).write_bytes(b'new preview' if mode == 'success' else b'')
                    return subprocess.CompletedProcess(command, 1 if mode == 'failed' else 0)
                with mock.patch.object(cli.subprocess, 'run', side_effect=render):
                    result = cli.export_pdf('test-soffice', docx)
                if mode == 'success':
                    self.assertEqual(result, str(pdf.resolve()))
                    self.assertEqual(pdf.read_bytes(), b'new preview')
                else:
                    self.assertIsNone(result)
                    self.assertEqual(pdf.read_bytes(), b'old preview')
                self.assertFalse(list(self.work.glob('.md2docx-pdf-*')))

    def test_percentage_table_uses_its_own_width(self):
        from xml.dom import minidom
        sys.path.insert(0, str(self.repo))
        try:
            from equation_layout import container_width
            # 表格占版心一半、两等宽列；旧首选列宽不能越过缩窄后的网格。
            doc = minidom.parseString(
                '<w:tbl xmlns:w="' + NS['w'] + '"><w:tblPr>'
                '<w:tblW w:type="pct" w:w="2500"/></w:tblPr>'
                '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
                '<w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="4000"/></w:tcPr><w:p/></w:tc>'
                '<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="4000"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>')
            self.assertAlmostEqual(container_width(doc.getElementsByTagName('w:p')[1], 400),
                                   100 - 10.8)
        finally:
            sys.path.pop(0)

    def test_math_and_references_in_footnotes(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                _, parts, _ = self.convert('note_math', mode, text=(
                    '正文[^1]。\n\n$$x=1 \\tag{7}$$\n\n'
                    '[^1]: 见式（7），其中 $R\\&D$ 表示名称。\n'))
                notes = ET.fromstring(parts['word/footnotes.xml'])
                self.assertTrue(any(' REF eq_1 ' in f.get(W + 'instr', '')
                                    for f in notes.findall('.//w:fldSimple', NS)))

    def test_equation_numbers_across_document_and_notes(self):
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                tree, parts, _ = self.convert('note_display', mode, text=(
                    '正文[^1]。\n\n$$x=1$$\n\n[^1]: $$y=2$$\n\n$$z=3$$\n'))
                notes = ET.fromstring(parts['word/footnotes.xml'])
                self.assertIn('（1）', ''.join(tree.itertext()))
                self.assertIn('（3）', ''.join(tree.itertext()))
                self.assertIn('（2）', ''.join(notes.itertext()))

    def test_reused_footnote_expands_all_references(self):
        text = ('结果甲[^a]，结果乙[^a]。\n\n图 7：方法\n\n表 9：数据\n\n'
                '$$x=1 \\tag{7} \\label{eq:x}$$\n\n'
                '[^a]: 见式（7）与式\\eqref{eq:x}、图 7 和表 9。样本为 9,000 个。')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                _, parts, _ = self.convert('reuse_note', mode, text, options=['--number-captions', '--strict'])
                notes = ET.fromstring(parts['word/footnotes.xml'])
                targets = [[f.get(W + 'instr').split()[1] for f in n.iter(W + 'fldSimple')]
                           for n in notes if n.find('.//w:footnoteRef', NS) is not None]
                self.assertEqual(targets, [['eq_1', 'eq_1', 'cap_fig_1', 'cap_tbl_1']] * 2)
                self.assertEqual(''.join(notes.itertext()).count('9,000'), 2)

    def test_verifier_rejects_lost_prose_and_references(self):
        src = self.work / 'prose_and_refs.md'
        _, parts, _ = self.convert(src.stem, number_style='chapter', text=(
            '# 2 方法\n\n$$x=1 \\tag{7}$$\n\n'
            '由式（7）可知，x<y and α>0。参见[Data](https://example.org/data)[^1]。\n\n[^1]: N=300.'))
        # 每次只改一处，汉字、公式数量及引用目标都保持不变。
        part = 'word/document.xml'
        original = parts[part]
        for pattern, replacement in (
                (rb'<w:footnoteReference\b[^>]*/>', b''),
                (rb'<w:hyperlink\b[^>]*>(.*?)</w:hyperlink>', rb'\1'),
                ('α'.encode(), b''),
                (rb'(<w:fldSimple w:instr=" REF [^"]+">.*?<w:t>)2-1', rb'\g<1>2-9')):
            with self.subTest(pattern=pattern):
                parts[part], count = re.subn(pattern, replacement, original, count=1, flags=re.S)
                self.assertEqual(count, 1)
                self.assert_verification_fails(src, parts, '[verify] 失败')

    def test_numeric_values_and_line_breaks_survive_conversion(self):
        src = self.work / 'quantities.md'
        text = ('对照组 **15** mg/L，实验组 -0.75%。误差 ± 0.3 mg / mL。12<br />24。见注[^1]。\n\n'
                '| 剂量 | 次数 |\n|---|---|\n| 5<br>10 | 3 |\n\n'
                '[^1]: 复测 1.3e-5<br/>7。代码 `5<br>10`。')
        body, notes = 'word/document.xml', 'word/footnotes.xml'
        for mode in ('omml', 'latex'):
            doc, parts, _ = self.convert(src.stem, mode, text, options=['--strict'])
            self.assertEqual(len(doc.findall('.//w:br', NS)), 2)
            self.assertEqual(len(doc.findall('.//w:tc//w:br', NS)), 1)
            foot = ET.fromstring(parts[notes])
            self.assertEqual(len(foot.findall('.//w:br', NS)), 1)
            self.assertIn('5<br>10', ''.join(foot.itertext()))
        # 保留所有汉字和公式，分别破坏数值、单位、正负号、换行和脚注中的指数。
        for name, pattern, replacement in (
                (body, b'>15<', b'>150<'), (body, b'mg/L', b'mg/mL'), (body, b'-0.75', b'0.75'),
                (body, '±'.encode(), b''), (body, b'mg / mL', b'mg / L'),
                (body, rb'<w:br\s*/>', b''), (notes, b'1.3e-5', b'1.3e-6')):
            with self.subTest(pattern=pattern):
                altered, count = re.subn(pattern, replacement, parts[name], count=1)
                self.assertEqual(count, 1)
                self.assert_verification_fails(src, {**parts, name: altered}, '数字或单位不符',
                                               '--strict', '--math-mode', mode)

        # 只改变单元格归属，数值、单位和顺序都不变。
        self.assertIn(b'>10<', parts[body])
        self.assertIn(b'>3<', parts[body])
        moved = parts[body].replace(b'>10<', b'><', 1).replace(b'>3<', b'>10 3<', 1)
        self.assert_verification_fails(src, {**parts, body: moved}, '所在单元格或脚注不符',
                                       '--strict', '--math-mode', mode)

    def test_verifier_rejects_measurements_even_if_preparation_made_them_refs(self):
        src = self.work / 'measured.md'
        text = ('图 7 与 9~15 mg/L。图 7 与 9 ± 0.2 mg/L。图 7 与 9,000 个样本。\n\n'
                '图 7 与 9~15（mg/L）。图 7 与 9 +/- 0.2。图 7 与 9～15\u202fmg/L。\n\n'
                '另见图 7 和 9。\n\n图 7：甲\n图 9：乙')
        _, parts, _ = self.convert(src.stem, text=text, options=['--number-captions', '--strict'])
        body = 'word/document.xml'
        ref = re.search(rb'<w:fldSimple w:instr=" REF cap_fig_2 .*?</w:fldSimple>', parts[body])[0]
        # 模拟预处理和成品一起出错，错误域有合法书签、正确的缓存和对应的中间标记。
        prepared = src.with_suffix('.pre.md')
        subprocess.run([sys.executable, str(self.repo / 'pre.py'), str(src), str(prepared),
                        '--number-captions'], check=True, capture_output=True)
        clean = prepared.read_text(encoding='utf-8')
        for value in ('9~15', '9 ±', '9,000', '9~15（', '9 +/-', '9～15'):
            with self.subTest(value=value):
                prepared.write_text(clean.replace(value, '⟦CAPREF:Figure:2⟧' + value[1:], 1), encoding='utf-8')
                wrong = b'</w:t></w:r>' + ref + b'<w:r><w:t xml:space="preserve">' + value[1:].encode()
                self.assertIn(value.encode(), parts[body])
                altered = parts[body].replace(value.encode(), wrong, 1)
                self.assert_verification_fails(src, {**parts, body: altered}, '图表编号改变了正文数字',
                                               '--number-captions', '--prepared-md', str(prepared))

    def test_verifier_rejects_swapped_number_caches(self):
        _, parts, _ = self.convert('range_refs')
        # 数字集合仍连续，但交换前两个公式的缓存值必须被拒绝。
        xml = parts['word/document.xml']
        pattern = rb'(<w:fldSimple w:instr=" SEQ [^"]+"><w:r><w:t>)([12])(</w:t>)'
        xml, count = re.subn(pattern, lambda m: m[1] + (b'2' if m[2] == b'1' else b'1') + m[3], xml)
        self.assertEqual(count, 2)
        parts['word/document.xml'] = xml
        self.assert_verification_fails(FIXTURES / 'range_refs.md', parts, '公式书签与编号不符')

    def test_image_caption_and_inline_alt(self):
        for inline in (False, True):
            text = '![示意图](<%s>)' % (FIXTURES / 'assets/plot.png')
            if inline:
                text = '前文' + text + '后文。'
            tree, _, _ = self.convert('image_alt', text=text)
            self.assertEqual(len(tree.findall('.//w:drawing', NS)), 1)

    def test_verifier_rejects_deleted_media_and_symbols(self):
        # 故意破坏产物，证明校验能检测错误，而不只是转换器输出能自洽。
        for name, pattern, expected in (
                ('literal_amp', rb'<m:t>&amp;</m:t>', '字面量 & 丢失'),
                ('image_and_math_latex', rb'<w:drawing>.*?</w:drawing>', '图片数量不符'),
                ('footnote', '注释内容'.encode(), '中文正文不一致')):
            with self.subTest(case=name):
                _, parts, _ = self.convert(name)
                part = 'word/footnotes.xml' if name == 'footnote' else 'word/document.xml'
                parts[part], count = re.subn(pattern, b'', parts[part], count=1, flags=re.S)
                self.assertEqual(count, 1)
                self.assert_verification_fails(FIXTURES / (name + '.md'), parts, expected)

    def test_verifier_rejects_wrong_existing_reference_target(self):
        _, parts, _ = self.convert('range_refs')
        parts['word/document.xml'] = parts['word/document.xml'].replace(
            b' REF eq_2 ', b' REF eq_3 ', 1)
        prepared = self.work / 'range_refs.pre.md'
        subprocess.run([sys.executable, str(self.repo / 'pre.py'),
                        str(FIXTURES / 'range_refs.md'), str(prepared)],
                       check=True, capture_output=True, text=True)
        self.assert_verification_fails(FIXTURES / 'range_refs.md', parts, 'REF 引用目标',
                                       '--prepared-md', str(prepared))

    def test_setext_heading(self):
        tree, _, _ = self.convert('setext_heading')
        headings = [p for p in tree.findall('.//w:p', NS)
                    if p.find('./w:pPr/w:pStyle[@w:val="Heading2"]', NS) is not None]
        self.assertEqual([''.join(p.itertext()) for p in headings], ['研究背景'])

    def test_unsupported_inline_math_fails(self):
        src = FIXTURES / 'unsupported_inline.md'
        out = self.work / 'unsupported-inline.docx'
        result = subprocess.run([sys.executable, str(self.repo / 'md2docx.py'),
                                 str(src), '-o', str(out)], capture_output=True, text=True)
        log = result.stdout + result.stderr
        self.assertNotEqual(result.returncode, 0, log)
        self.assertFalse(out.exists())
        self.assertIn('行内公式数量不符', log)
        self.assertNotIn('全部检查通过', log)
        tree, _, _ = self.convert('unsupported_inline', 'latex')
        self.assertIn(r'\ce{H2O}', ''.join(tree.itertext()))


if __name__ == '__main__':
    unittest.main(verbosity=2)
