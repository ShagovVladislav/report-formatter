import hashlib
import json
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
from reportfmt.engine import ROOT,NS,process
from reportfmt.markdown import build_markdown,pandoc_path


try:
    pandoc_path();AVAILABLE=True
except RuntimeError:AVAILABLE=False


@unittest.skipUnless(AVAILABLE,'Pandoc not installed')
class MarkdownTests(unittest.TestCase):
    def setUp(self):self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name)
    def tearDown(self):self.tmp.cleanup()
    def test_complete_example(self):
        source=ROOT/'examples/report.md';before=hashlib.sha256(source.read_bytes()).hexdigest()
        out=self.root/'report.docx'
        result=build_markdown(source,out,references=ROOT/'examples/sources.json')
        self.assertEqual(result['needs_fixes'],0,result['remaining']);self.assertEqual(result['errors'],0)
        self.assertEqual(process(out)['needs_fixes'],0)
        self.assertEqual(hashlib.sha256(source.read_bytes()).hexdigest(),before)
        with ZipFile(out) as z:
            tree=E.fromstring(z.read('word/document.xml'))
            self.assertTrue(any(n.startswith('word/media/')for n in z.namelist()))
        text=''.join(tree.xpath('.//w:t/text()',namespaces=NS))
        self.assertIn('Иванов И.И.',text);self.assertNotIn('Эта запись не используется',text)
        self.assertGreaterEqual(len(tree.xpath('.//m:oMath',namespaces=NS)),4)
        refs=tree.xpath('.//w:p[w:r/w:t[contains(.,"User’s Guide [Электронный ресурс] // Pandoc URL:")]]',namespaces=NS)
        self.assertTrue(refs)
    def test_unknown_reference(self):
        md=self.root/'bad.md';md.write_text('# ВВЕДЕНИЕ\nТекст [@unknown].',encoding='utf-8')
        with self.assertRaisesRegex(ValueError,'Нет источника'):
            build_markdown(md,self.root/'bad.docx',references=ROOT/'examples/sources.json',cover=False)
        self.assertFalse((self.root/'bad.docx').exists())
    def test_code_fence_is_literal(self):
        md=self.root/'code.md';md.write_text('# ВВЕДЕНИЕ\n\n```python\n# 7 code\na[9] = 0.12345\n```\n',encoding='utf-8')
        out=self.root/'code.docx';build_markdown(md,out,cover=False)
        with ZipFile(out)as z:r=E.fromstring(z.read('word/document.xml'))
        self.assertIn('a[9] = 0.12345',''.join(r.xpath('.//w:t/text()',namespaces=NS)))
    def test_locator_is_not_silently_discarded(self):
        md=self.root/'locator.md';md.write_text('# ВВЕДЕНИЕ\nТекст [@pandoc, p. 5].',encoding='utf-8')
        with self.assertRaisesRegex(ValueError,'Поддерживаются ссылки'):
            build_markdown(md,self.root/'out.docx',references=ROOT/'examples/sources.json',cover=False)


if __name__=='__main__':unittest.main()
