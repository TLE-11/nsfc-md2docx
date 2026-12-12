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

    def convert(self, text, mode='omml', success=True):
        (self.work / 'input.md').write_text(text, encoding='utf-8')
        result = subprocess.run([sys.executable, 'md2docx.py', 'input.md', '--strict', '--math-mode', mode],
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
