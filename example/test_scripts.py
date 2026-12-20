"""真实 DOCX 回归，核对正文与脚注的上下标，防止把 10⁶ 写成 106。"""
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile


W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def script_runs(xml):
    result = []
    for run in ET.fromstring(xml).iter(W + 'r'):
        align = run.find(W + 'rPr/' + W + 'vertAlign')
        if align is not None:
            result.append((align.get(W + 'val'), ''.join(run.itertext())))
    return result


class ScriptTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temp = tempfile.TemporaryDirectory(prefix='nsfc-scripts-')
        cls.addClassCleanup(temp.cleanup)
        cls.work = Path(temp.name)
        for source in Path(__file__).resolve().parents[1].glob('*.py'):
            shutil.copy2(source, cls.work)
        cls.out = cls.work / 'input.docx'

    def convert(self, text, mode='omml', success=True, options=()):
        (self.work / 'input.md').write_text(text, encoding='utf-8')
        result = subprocess.run([sys.executable, 'md2docx.py', 'input.md', '--strict', '--math-mode', mode, *options],
                                cwd=self.work, capture_output=True, text=True)
        log = result.stdout + result.stderr
        self.assertEqual(result.returncode == 0, success, log)
        return log

    def test_scientific_text_with_links_tables_and_notes(self):
        text = ('# 10<sup>6</sup> 个样本\n\n'
                '[CO<SUB>2</SUB>](https://example.org/gas)，10^3^，H~2~O。见注[^a]。\n\n'
                '行内公式 $x^2$，保留 a^$n$^，原文 `10<sup>6</sup>`。<!-- <sub>ignored</sub> -->\n\n'
                '| 面积 | 浓度 |\n|---|---|\n| 4 m<sup>2</sup> | 10<sup>−3</sup> |\n\n'
                '[^a]: A<sub>i</sub> 和 B<sup class="n">**n**</sup>。')
        sup, sub = 'superscript', 'subscript'
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                self.convert(text, mode)
                with ZipFile(self.out) as z:
                    body = z.read('word/document.xml')
                    self.assertEqual(script_runs(body), [(sup, '6'), (sub, '2'), (sup, '3'),
                                                         (sub, '2'), (sup, '2'), (sup, '−3')])
                    self.assertEqual(script_runs(z.read('word/footnotes.xml')), [(sub, 'i'), (sup, 'n')])
                    self.assertIn('10<sup>6</sup>', ''.join(ET.fromstring(body).itertext()))
                    self.assertIn(b'https://example.org/gas', z.read('word/_rels/document.xml.rels'))

    def test_invalid_scripts_preserve_output(self):
        self.convert('旧稿')
        previous = self.out.read_bytes()
        for text in ('10<sup>6', '10<sup>6</sub>', '10<sup/>6', '10<sup>n<sub>i</sub></sup>',
                     '10<sup>$x$</sup>'):
            with self.subTest(text=text):
                self.assertIn('上下标', self.convert(text, success=False))
                self.assertEqual(self.out.read_bytes(), previous)

    def test_conditions_and_numeric_ranges_in_prose_tables_and_notes(self):
        condition = ('判断 p<α 且 z >0。当 x<y 且 y-x>2 时保留样本。'
                     '当 p<α 且 Z-score>1.96 或 p<α 且 t 值>2 时复核。a<b 且 b-a>5。')
        ranges = '工作温度20~30℃，湿度40~60%。低温和高温20~30℃/40~55℃。1~2／3~4。'
        sentence = condition + ranges
        text = (sentence + '\n\n| 项目 | 条件 |\n|---|---|\n| 甲 | ' + sentence + ' |\n\n'
                '第1~3组与第4~6组，取值-1.2~-0.8、2.3~4.5；x<y and z > 0。见注[^a]。\n\n'
                '[^a]: ' + sentence)
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                self.convert(text, mode)
                with ZipFile(self.out) as z:
                    body = z.read('word/document.xml')
                    notes = z.read('word/footnotes.xml')
                    visible = ''.join(ET.fromstring(body).itertext())
                    self.assertEqual(visible.count(sentence), 2)
                    self.assertIn(sentence, ''.join(ET.fromstring(notes).itertext()))
                    self.assertIn('第1~3组与第4~6组，取值-1.2~-0.8、2.3~4.5；x<y and z > 0。', visible)
                    self.assertEqual(script_runs(body) + script_runs(notes), [])

    def test_ranges_keep_scripts_strikeout_code_and_link_targets(self):
        text = ('CO~2~、H<sub>2</sub>O、x1~2~3，~~旧值~~。'
                '[1~3、5~7](https://example.org/1~3,5~7) 和 `CO~2~`。'
                '<span title="p and q">说明</span><!-- hidden --> 行内公式 $x_2$。'
                '甲<input disabled checked><!-- p<α 且 t 值>2 -->乙。'
                '代码 `x<y 且 y-x>2，20~30℃/40~55℃`。')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                self.convert(text, mode)
                with ZipFile(self.out) as z:
                    body = z.read('word/document.xml')
                    doc = ET.fromstring(body)
                    self.assertEqual(script_runs(body), [('subscript', '2')] * 3)
                    self.assertIn('1~3、5~7 和 CO~2~。说明', ''.join(doc.itertext()))
                    self.assertIn('甲乙。代码 x<y 且 y-x>2，20~30℃/40~55℃。', ''.join(doc.itertext()))
                    self.assertIn(b'https://example.org/1~3,5~7', z.read('word/_rels/document.xml.rels'))
                    struck = [r for r in doc.iter(W + 'r') if r.find(W + 'rPr/' + W + 'strike') is not None]
                    self.assertEqual([''.join(r.itertext()) for r in struck], ['旧值'])

    def test_range_endpoints_keep_reference_fields(self):
        text = ('见图7~8和图9~10。\n\n见式（7）~（8）和式（9）~（10）。\n\n'
                + '\n'.join('图%d：样本' % n for n in range(7, 11)) + '\n\n'
                + '\n\n'.join('$$x=%d \\tag{%d}$$' % (n, n) for n in range(7, 11)))
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                self.convert(text, mode, options=('--number-captions',))
                with ZipFile(self.out) as z:
                    doc = ET.fromstring(z.read('word/document.xml'))
                    visible = ''.join(doc.itertext())
                    self.assertIn('见图1~2和图3~4。', visible)
                    self.assertIn('见式（1）~（2）和式（3）~（4）。', visible)
                    refs = [f.get(W + 'instr').split()[1] for f in doc.iter(W + 'fldSimple')
                            if ' REF ' in f.get(W + 'instr')]
                    self.assertEqual(refs, [kind + str(n) for kind in ('cap_fig_', 'eq_') for n in range(1, 5)])

    def test_verifier_rejects_lost_or_inverted_superscript(self):
        self.convert('10<sup>6</sup> cells')
        with ZipFile(self.out) as z:
            parts = {name: z.read(name) for name in z.namelist()}
        for value in (b'baseline', b'subscript'):
            with self.subTest(align=value):
                with ZipFile(self.out, 'w') as z:
                    for name, data in parts.items():
                        if name == 'word/document.xml':
                            data = data.replace(b'"superscript"', b'"' + value + b'"')
                        z.writestr(name, data)
                result = subprocess.run([sys.executable, 'verify.py', 'input.md', 'input.docx'],
                                        cwd=self.work, capture_output=True, text=True)
                self.assertNotEqual(result.returncode, 0)
                self.assertIn('上下标', result.stdout)


if __name__ == '__main__':
    unittest.main(verbosity=2)
