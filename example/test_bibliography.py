"""真实 Pandoc citeproc 转换，直接检查引用、文末条目和失败保护。"""
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
import zipfile


class BibliographyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory(prefix='nsfc-cite-')
        cls.addClassCleanup(cls.temp.cleanup)
        cls.work = Path(cls.temp.name)
        for source in Path(__file__).resolve().parents[1].glob('*.py'):
            shutil.copy2(source, cls.work)
        cls.out = cls.work / 'input.docx'
        cls.bib = cls.work / '参考 文献.bib'
        cls.bib.write_text(
            '@article{li, author={{李明}}, title={协同调度策略研究}, year={2026}, journal={计算机学报}}\n'
            '@book{wu, author={{吴军}}, title={分布式系统}, year={2021}, publisher={示例出版社}}\n'
            '@book{math, author={{赵明}}, title={关于 $E=mc^2$ 的讨论}, year={2010}}\n'
            '@book{unused, title={未引用文献}, year={1999}}\n', encoding='utf-8')
        (cls.work / 'numeric.csl').write_text('''\
<style xmlns="http://purl.org/net/xbiblio/csl" version="1.0" class="in-text">
  <info><title>Test</title><id>urn:example:test</id><updated>2026-01-01T00:00:00Z</updated></info>
  <citation><layout prefix="[" suffix="]" delimiter=", "><text variable="citation-number"/></layout></citation>
  <bibliography><layout><text variable="citation-number" prefix="[" suffix="] "/><text variable="title"/></layout></bibliography>
</style>''', encoding='utf-8')

    def convert(self, text, *options, error=None):
        (self.work / 'input.md').write_text(text, encoding='utf-8')
        result = subprocess.run([sys.executable, 'md2docx.py', 'input.md', *options],
                                cwd=self.work, capture_output=True, text=True)
        log = result.stdout + result.stderr
        if error:
            self.assertNotEqual(result.returncode, 0, log)
            self.assertIn(error, log)
            return
        self.assertEqual(result.returncode, 0, log)
        with zipfile.ZipFile(self.out) as z:
            doc = ET.fromstring(z.read('word/document.xml'))
            links = ET.fromstring(z.read('word/_rels/document.xml.rels'))
        return [''.join(p.itertext()).strip() for p in doc.findall('.//{*}p')], links, log

    def test_citations_and_literals(self):
        text = (r'正文 [@li]，另见 \cite{li, wu}。' '\n\n'
                r'代码 `\cite{code}`，转义 \\cite{literal}，[下载](https://example.org/\cite{url})。')
        for mode in ('omml', 'latex'):
            with self.subTest(mode=mode):
                paras, links, _ = self.convert(text, '--bibliography', self.bib.name,
                                               '--math-mode', mode, '--strict')
                self.assertIn('李明', paras[0])
                self.assertIn('吴军', paras[0])
                self.assertIn(r'代码 \cite{code}，转义 \cite{literal}', paras[1])
                self.assertTrue(any(r'\cite' in link.get('Target', '') for link in links))
                self.assertEqual(paras[2], '参考文献')
                self.assertEqual(len(paras[3:]), 2)
                for title in ('协同调度策略研究', '分布式系统'):
                    self.assertEqual(''.join(paras[3:]).count(title), 1)

    def test_csl_and_existing_heading(self):
        text = r'正文 \cite{li,wu}，另见 [@wu]。' '\n\n# 参考文献'
        paras, _, _ = self.convert(text, '--bibliography', self.bib.name, '--csl', 'numeric.csl')
        self.assertEqual(paras, ['正文 [1, 2]，另见 [2]。', '参考文献', '[1] 协同调度策略研究', '[2] 分布式系统'])

    def test_latex_formula_in_bibliography(self):
        paras, _, _ = self.convert('模型 $A+B$ 见 [@math]。', '--bibliography', self.bib.name,
                                   '--math-mode', 'latex', '--strict')
        self.assertIn('$A+B$', paras[0])
        self.assertIn('$E=mc^2$', paras[-1])

    def test_missing_key_and_failed_conversions_preserve_output(self):
        text = r'正文 [@li]，另见 \cite{unknown}。'
        paras, _, _ = self.convert(text)
        self.assertEqual(paras, [text])
        _, _, log = self.convert(text, '--bibliography', self.bib.name)
        self.assertEqual(log.count('unknown'), 1)
        old = self.out.read_bytes()
        (self.work / 'bad.csl').write_text('not XML', encoding='utf-8')
        self.convert(text, '--strict', '--bibliography', self.bib.name, error='unknown')
        self.convert(text, '--strict', error='--bibliography')
        self.convert(text, '--bibliography', self.bib.name, '--csl', 'bad.csl', error='参考文献处理失败')
        self.assertEqual(self.out.read_bytes(), old)


if __name__ == '__main__':
    unittest.main(verbosity=2)
