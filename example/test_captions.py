"""图表编号、引用目标和保留原稿的真实转换回归。"""
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
import zipfile


W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


class CaptionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temp = tempfile.TemporaryDirectory(prefix='nsfc-captions-')
        cls.addClassCleanup(temp.cleanup)
        cls.work = Path(temp.name)
        root = Path(__file__).resolve().parents[1]
        for source in root.glob('*.py'):
            shutil.copy2(source, cls.work)
        shutil.copy2(root / 'example/fixtures/assets/plot.png', cls.work)
        cls.out = cls.work / 'input.docx'

    def convert(self, text, *options, success=True):
        (self.work / 'input.md').write_text(text, encoding='utf-8')
        result = subprocess.run([sys.executable, 'md2docx.py', 'input.md', *options],
                                cwd=self.work, capture_output=True, text=True)
        log = result.stdout + result.stderr
        self.assertEqual(result.returncode == 0, success, log)
        with zipfile.ZipFile(self.out) as z:
            return ET.fromstring(z.read('word/document.xml')), log

    def test_independent_sequences_and_forward_references(self):
        text = ('如图 7、图 8 和表7 所示，见式（6）。\n\n'
                '![示意图](plot.png)\n**图 8：系统结构**\n表7: 参数\n图 7：细节\n\n'
                '图 8 和图 7 对比。另见表 7。\n\n$$x=1 \\tag{6}$$')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, _ = self.convert(text, '--number-captions', '--math-mode', mode, '--strict')
                paras = list(doc.iter(W + 'p'))
                titles = [p for p in paras if p.find(W + 'pPr/' + W + 'pStyle[@' + W + 'val="Caption"]') is not None]
                self.assertEqual([''.join(p.itertext()) for p in titles],
                                 ['图 1：系统结构', '表1: 参数', '图 2：细节'])
                self.assertIsNotNone(titles[0].find('.//{*}fldSimple/{*}r/{*}rPr/{*}b'))
                self.assertIn('如图 2、图 1 和表1 所示，见式（1）。', ''.join(doc.itertext()))
                self.assertIn('图 1 和图 2 对比。另见表 1。', ''.join(doc.itertext()))
                commands = [f.get(W + 'instr').split() for f in doc.iter(W + 'fldSimple')]
                self.assertEqual([c[1] for c in commands if c[0] == 'SEQ'],
                                 ['Figure', 'Table', 'Figure', 'eqn'])
                self.assertEqual([c[1] for c in commands if c[0] == 'REF'],
                                 ['cap_fig_2', 'cap_fig_1', 'cap_tbl_1', 'eq_1',
                                  'cap_fig_1', 'cap_fig_2', 'cap_tbl_1'])

    def test_literals_and_opt_in(self):
        text = ('图9：标题\n\n见图9。地图9、图9.1、表9-1和代表9不变。\n\n'
                r'代码 `图9`，数学 $\text{图9}$，见[原文](https://example.org/图9)。'
                '\n\n~~~\n表8：代码\n~~~\n\n![图 12：补充](plot.png){#manual}\n\n[查看图 12](#manual)')
        off, _ = self.convert(text)
        self.assertIn('见图9。', ''.join(off.itertext()))
        self.assertFalse(list(off.iter(W + 'fldSimple')))
        doc, _ = self.convert(text, '--number-captions', '--strict')
        visible = ''.join(doc.itertext())
        self.assertIn('见图1。地图9、图9.1、表9-1和代表9不变。', visible)
        self.assertIn('代码 图9，数学 图9，见原文。', visible)
        self.assertIn('表8：代码', visible)
        self.assertIn('查看图 12', visible)
        with zipfile.ZipFile(self.out) as z:
            rels = ET.fromstring(z.read('word/_rels/document.xml.rels'))
            self.assertIn('https://example.org/图9', [r.get('Target') for r in rels])

    def test_shortcut_links_and_images_keep_their_keys(self):
        text = ('图7：结果\n\n图9：比较\n\n见[图7]、[式（8）]、[图9]和图7。'
                '\n\n配图![表5]，附图![式（8）](plot.png)。\n\n$$x=1 \\tag{8}$$\n\n'
                '[图7]: https://example.org/figure7\n[式（8）]: https://example.org/equation8\n'
                '[表5]: plot.png')
        doc, _ = self.convert(text, '--number-captions', '--strict')
        self.assertIn('见图7、式（8）、[图2]和图1。', ''.join(doc.itertext()))
        self.assertEqual([''.join(link.itertext()) for link in doc.iter(W + 'hyperlink')],
                         ['图7', '式（8）'])
        self.assertEqual(len(list(doc.iter(W + 'drawing'))), 2)

    def test_quantities_and_grouped_references(self):
        counts = '绘制折线图 7 张，生成统计表 5 张。每张数据表 5 列，共 100 行。另有插图 12 幅。'
        text = (counts + '\n\n如图 7、9 所示，见表 5 和 6。图 **9** 与 5 个样本。'
                '表 5 列出了参数。图 7 至 9，表 5～6。\n\n'
                '对比图 7 与 9 mg/L 的实测值。表 5 和 **6** GHz。图 9 Mean 曲线。'
                '见图 7 与 11 ℃ 下的结果，另见表 6 和 5 μm 的样本。'
                '图 7 与 9 **mM**，表 6 和 5 毫克/升。图 7 与 9 × 10³ 米。'
                '图 7 与 9 IU/mL，图 7 与 9 kDa，图 7 与 9 mmHg，图 7 与 9 wt%。\n\n'
                '图 7：甲\n图 9：乙\n表 5：丙\n表 6：丁')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, _ = self.convert(text, '--number-captions', '--math-mode', mode, '--strict')
                paragraphs = list(doc.iter(W + 'p'))
                self.assertEqual(''.join(paragraphs[0].itertext()), counts)
                self.assertEqual(''.join(paragraphs[1].itertext()),
                                 '如图 1、2 所示，见表 1 和 2。图 2 与 5 个样本。表 1 列出了参数。图 1 至 2，表 1～2。')
                self.assertEqual(''.join(paragraphs[2].itertext()),
                                 '对比图 1 与 9 mg/L 的实测值。表 1 和 6 GHz。图 2 Mean 曲线。'
                                 '见图 1 与 11 ℃ 下的结果，另见表 2 和 5 μm 的样本。'
                                 '图 1 与 9 mM，表 2 和 5 毫克/升。图 1 与 9 × 10³ 米。'
                                 '图 1 与 9 IU/mL，图 1 与 9 kDa，图 1 与 9 mmHg，图 1 与 9 wt%。')
                refs = [f.get(W + 'instr').split()[1] for f in doc.iter(W + 'fldSimple')
                        if ' REF ' in f.get(W + 'instr')]
                both = ['cap_fig_1', 'cap_fig_2', 'cap_tbl_1', 'cap_tbl_2']
                self.assertEqual(refs, both + ['cap_fig_2', 'cap_tbl_1'] + both
                                 + ['cap_fig_1', 'cap_tbl_1', 'cap_fig_2', 'cap_fig_1', 'cap_tbl_2',
                                    'cap_fig_1', 'cap_tbl_2', 'cap_fig_1'] + ['cap_fig_1'] * 4)

    def test_ranges_and_uncertainties_are_not_reference_numbers(self):
        text = ('图 7 与 9,000 个样本。图 7 与 **9** ± 0.2 mg/L。图 7 与 9~15 mg/L。\n\n'
                '表 7 和 9 至 15.5 ℃。表 7 与 12～15 人。图 7 与 9,000,000。\n\n'
                '图 7~9 与 9~15 mg/L。图 7 至 9 和 9±1。图 7 与 9 分别给出结果。\n\n'
                '图 7 与 9~15（mg/L）。图 7 与 9 +/- 0.2 mg/L。图 7 与 9 ∓ 1。见图 7（A）。\n\n'
                '图 7：甲\n图 9：乙\n表 7：丙')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, _ = self.convert(text, '--number-captions', '--strict', '--math-mode', mode)
                paragraphs = [''.join(p.itertext()) for p in doc.iter(W + 'p')]
                self.assertEqual(paragraphs[:4], [
                    '图 1 与 9,000 个样本。图 1 与 9 ± 0.2 mg/L。图 1 与 9~15 mg/L。',
                    '表 1 和 9 至 15.5 ℃。表 1 与 12～15 人。图 1 与 9,000,000。',
                    '图 1~2 与 9~15 mg/L。图 1 至 2 和 9±1。图 1 与 2 分别给出结果。',
                    '图 1 与 9~15（mg/L）。图 1 与 9 +/- 0.2 mg/L。图 1 与 9 ∓ 1。见图 1（A）。'])
                refs = [f.get(W + 'instr').split()[1] for f in doc.iter(W + 'fldSimple')
                        if ' REF ' in f.get(W + 'instr')]
                self.assertEqual(refs, ['cap_fig_1'] * 3 + ['cap_tbl_1'] * 2 + ['cap_fig_1']
                                 + ['cap_fig_1', 'cap_fig_2'] * 3 + ['cap_fig_1'] * 4)

    def test_soft_wrapped_references_and_quantities(self):
        text = ('如图 7、\n9 所示。另见表\n5。\n\n'
                '结合图 7 和 9 名专家的评分，参照表 5 与 11 位评审的意见。'
                '如图 7 与 **9**\n名研究员所示。图 9 位于下页。\n\n'
                '另见图 7、\n\n9 是下一段的数字。\n\n'
                '图 7：甲\n图 9：乙\n表 5：丙')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, _ = self.convert(text, '--number-captions', '--strict', '--math-mode', mode)
                paragraphs = [''.join(p.itertext()).replace(' ', '') for p in doc.iter(W + 'p')]
                self.assertEqual(paragraphs[:4], [
                    '如图1、2所示。另见表1。',
                    '结合图1和9名专家的评分，参照表1与11位评审的意见。如图1与9名研究员所示。图2位于下页。',
                    '另见图1、', '9是下一段的数字。'])
                refs = [f.get(W + 'instr').split()[1] for f in doc.iter(W + 'fldSimple')
                        if ' REF ' in f.get(W + 'instr')]
                self.assertEqual(refs, ['cap_fig_1', 'cap_fig_2', 'cap_tbl_1', 'cap_fig_1',
                                        'cap_tbl_1', 'cap_fig_1', 'cap_fig_2', 'cap_fig_1'])

    def test_bold_series_preserves_formatting_and_targets(self):
        text = '见图 __7__、__9__。另见**图 7**、**9**。\n\n图 7：甲\n图 9：乙'
        doc, _ = self.convert(text, '--number-captions', '--strict')
        first = next(doc.iter(W + 'p'))
        self.assertEqual(''.join(first.itertext()), '见图 1、2。另见图 1、2。')
        fields = list(first.iter(W + 'fldSimple'))
        self.assertEqual([f.get(W + 'instr').split()[1] for f in fields], ['cap_fig_1', 'cap_fig_2'] * 2)
        self.assertTrue(all(f.find('.//' + W + 'b') is not None for f in fields))

    def test_bold_names_numbers_and_entire_references(self):
        text = ('由**公式**（7）算得，结果见**图** 7 和**表** 9。\n\n'
                '由公式（**7**）算得，结果见图 **7** 和表 **9**。\n\n'
                '由**公式（7）**算得，结果见**图 7** 和**表 9**。\n\n'
                '见[**图** 7 和**公式**（7）](https://example.org) 与 `**表** 9`。\n\n'
                '图 7：甲\n表 9：乙\n\n$$x=1 \\tag{7}$$')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                doc, _ = self.convert(text, '--number-captions', '--strict', '--math-mode', mode)
                paragraphs = list(doc.iter(W + 'p'))
                for p, bold in zip(paragraphs, ['公式图表', '111', '公式（1）图 1表 1']):
                    self.assertEqual(''.join(p.itertext()), '由公式（1）算得，结果见图 1 和表 1。')
                    fields = [f.get(W + 'instr').split()[1] for f in p.iter(W + 'fldSimple')]
                    self.assertEqual(fields, ['eq_1', 'cap_fig_1', 'cap_tbl_1'])
                    self.assertEqual(''.join(''.join(r.itertext()) for r in p.iter(W + 'r')
                                             if r.find(W + 'rPr/' + W + 'b') is not None), bold)
                self.assertEqual(''.join(paragraphs[3].itertext()), '见图 7 和公式（7） 与 **表** 9。')
                self.assertIsNone(paragraphs[3].find('.//' + W + 'fldSimple'))

    def test_strict_rejects_missing_group_member_and_colliding_manual_caption(self):
        for text, issue in [('见图7、9。\n\n图7：结果', '找不到图 9'),
                            ('![图 1：主流程](plot.png)\n\n![[plot.png]]\n图 7：另一方案',
                             '手工题注图 1 与自动编号重复')]:
            with self.subTest(issue=issue):
                _, log = self.convert(text, '--number-captions')
                self.assertIn(issue, log)
                old = self.out.read_bytes()
                _, log = self.convert(text, '--number-captions', '--strict', success=False)
                self.assertIn(issue, log)
                self.assertEqual(self.out.read_bytes(), old)

    def test_ambiguous_and_missing_references(self):
        text = '图 7：第一幅\n图 7：第二幅\n\n如图 7 和表 3 所示。'
        doc, log = self.convert(text, '--number-captions')
        self.assertIn('重复', log)
        self.assertIn('找不到表 3', log)
        self.assertIn('如图 7 和表 3 所示。', ''.join(doc.itertext()))
        self.assertFalse(any(' REF ' in f.get(W + 'instr', '') for f in doc.iter(W + 'fldSimple')))
        old = self.out.read_bytes()
        self.convert(text, '--number-captions', '--strict', success=False)
        self.assertEqual(self.out.read_bytes(), old)

    def test_verifier_rejects_wrong_reference_and_bookmark(self):
        self.convert('图7：结果\n图8：分析\n\n见图7。', '--number-captions')
        subprocess.run([sys.executable, 'pre.py', 'input.md', 'prepared.md', '--number-captions'],
                       cwd=self.work, check=True, capture_output=True)
        with zipfile.ZipFile(self.out) as z:
            parts = {key: z.read(key) for key in z.namelist()}
        original = parts['word/document.xml']
        for before, after in ((b' REF cap_fig_1 ', b' REF cap_fig_2 '),
                              (b'w:name="cap_fig_1"', b'w:name="cap_fig_2"')):
            with self.subTest(before=before):
                self.assertIn(before, original)
                parts['word/document.xml'] = original.replace(before, after, 1)
                with zipfile.ZipFile(self.out, 'w') as z:
                    for key, data in parts.items():
                        z.writestr(key, data)
                result = subprocess.run([sys.executable, 'verify.py', 'input.md', 'input.docx',
                                         '--number-captions', '--prepared-md', 'prepared.md'],
                                        cwd=self.work, capture_output=True, text=True)
                self.assertNotEqual(result.returncode, 0)
                self.assertIn('[verify] 失败: 图表', result.stdout)


if __name__ == '__main__':
    unittest.main(verbosity=2)
