import io
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from docx import Document
from lxml import etree as E
from reportfmt.engine import NS,W,M,Package,process,alltext


class LatestRulesTests(unittest.TestCase):
    def setUp(self):self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name)
    def tearDown(self):self.tmp.cleanup()
    def fix(self,doc):
        source=self.root/'source.docx';out=self.root/'out.docx';doc.save(source);before=source.read_bytes()
        result=process(source,out)
        self.assertEqual(source.read_bytes(),before)
        self.assertEqual(result['needs_fixes'],0,result['remaining']);self.assertEqual(result['errors'],0)
        return Package(out)
    def doc(self):
        doc=Document();doc.add_heading('ВВЕДЕНИЕ',1);return doc
    def test_equations_unicode_scripts_and_run_scripts(self):
        doc=self.doc();p=doc.add_paragraph('Выражение x');p.add_run('²');p.add_run(' + y_1^2 = z; площадь см³; число 10⁻³.')
        p=doc.add_paragraph('Метки A');p.add_run('i').font.subscript=True;p.add_run(' и 10');p.add_run('-2').font.superscript=True
        doc.add_paragraph('Равенство q = (d - μ) / w, источник [1].')
        doc.add_paragraph('y = x^2 + 1 (3)')
        doc.add_heading('СПИСОК ЛИТЕРАТУРЫ',1);doc.add_paragraph('1. Источник')
        pkg=self.fix(doc)
        self.assertGreaterEqual(len(pkg.document.xpath('.//m:sSup',namespaces=NS)),5)
        self.assertGreaterEqual(len(pkg.document.xpath('.//m:sSub',namespaces=NS)),2)
        self.assertFalse(pkg.document.xpath('.//w:vertAlign[@w:val="superscript" or @w:val="subscript"]',namespaces=NS))
        self.assertIn('[1]',''.join(pkg.document.xpath('.//w:t/text()',namespaces=NS)))
        self.assertFalse(any('²' in (t.text or '') or '⁻³' in (t.text or '') for t in pkg.document.xpath('.//w:t|.//m:t',namespaces=NS)))
    def test_native_list_linked_to_styles_and_structural_excluded(self):
        doc=self.doc();doc.add_heading('4 МЕТОД',1);doc.add_heading('4.1 Обработка',2);doc.add_heading('4.2 Проверка',2)
        doc.add_heading('9 РЕЗУЛЬТАТЫ',1);doc.add_heading('9.5 Метрики',2);doc.add_heading('ЗАКЛЮЧЕНИЕ',1)
        pkg=self.fix(doc);tree=pkg.numbering
        definition=tree.xpath('./w:abstractNum[w:name[@w:val="ReportFormatterHeadings"]]',namespaces=NS)[0]
        levels=definition.findall('w:lvl',NS)
        self.assertEqual([x.find('w:lvlText',NS).get(W+'val')for x in levels],['%1','%1.%2'])
        self.assertIsNone(levels[1].find('w:lvlRestart',NS))  # restart after previous level by default
        self.assertEqual(levels[1].find('w:pPr/w:ind',NS).get(W+'firstLine'),'709')
        for lvl in levels:
            sid=lvl.find('w:pStyle',NS).get(W+'val')
            self.assertIsNotNone(pkg.style_map[sid].find('w:pPr/w:numPr/w:numId',NS))
            self.assertEqual(lvl.find('w:suff',NS).get(W+'val'),'tab')
            self.assertIsNone(lvl.find('w:pPr/w:tabs',NS))
        self.assertEqual(alltext(pkg.body[1]),'МЕТОД')
        self.assertEqual(pkg.body[0].find('w:pPr/w:numPr/w:numId',NS).get(W+'val'),'0')
        self.assertEqual(pkg.body[-2].find('w:pPr/w:numPr/w:numId',NS).get(W+'val'),'0')
    def test_plain_bibliography_urls_and_new_page(self):
        doc=self.doc();doc.add_paragraph('Описание [1].')
        h=doc.add_paragraph('БИБЛИОГРАФИЧЕСКИЙ СПИСОК');h.paragraph_format.page_break_before=False
        p=doc.add_paragraph('1. Название. URL: ')
        link=E.SubElement(p._p,W+'hyperlink');r=E.SubElement(link,W+'r');E.SubElement(r,W+'t').text='https://example.com'
        pkg=self.fix(doc)
        self.assertFalse(pkg.document.xpath('.//w:hyperlink',namespaces=NS))
        heading=next(p for p in pkg.body if alltext(p)=='БИБЛИОГРАФИЧЕСКИЙ СПИСОК')
        self.assertIsNotNone(heading.find('w:pPr/w:pageBreakBefore',NS))
        self.assertEqual(heading.find('w:pPr/w:pageBreakBefore',NS).get(W+'val'),'1')
        self.assertIn('https://example.com',alltext(pkg.body[-2]))
    def test_em_dashes_and_literal_code_preserved_except_dash(self):
        doc=self.doc();doc.add_paragraph('Пример — пояснение.')
        p=doc.add_paragraph();r=p.add_run('x_1 = 0.12345 — literal');r.font.name='Consolas'
        doc.sections[0].footer.paragraphs[0].text='Тест — отчёт'
        pkg=self.fix(doc)
        self.assertNotIn('—',alltext(pkg.document))
        self.assertIn('x_1 = 0.12345 - literal',alltext(pkg.document))
        self.assertNotIn('—',pkg.parts['word/footer1.xml'].decode())
    def test_explicit_latex_and_footnote_reference_kept(self):
        doc=self.doc();p=doc.add_paragraph(r'Формула $E = mc^2$ и ссылка ')
        r=E.SubElement(p._p,W+'r');E.SubElement(r,W+'footnoteReference').set(W+'id','4')
        pkg=self.fix(doc)
        self.assertTrue(pkg.document.xpath('.//m:sSup',namespaces=NS))
        self.assertEqual(len(pkg.document.xpath('.//w:footnoteReference',namespaces=NS)),1)

    def test_toc_number_separator_not_a_leader(self):
        doc=self.doc();style=doc.styles.add_style('TOC 1',1)
        p=doc.add_paragraph(style=style);p.add_run('1');p.add_run().add_tab();p.add_run('МЕТОД');p.add_run().add_tab();p.add_run('4')
        pp=E.SubElement(p._p,W+'pPr') if p._p.find('w:pPr',NS) is None else p._p.find('w:pPr',NS)
        tabs=E.SubElement(pp,W+'tabs');E.SubElement(tabs,W+'tab').set(W+'pos','9354')
        pkg=self.fix(doc);toc=next(p for p in pkg.body if pkg.style_name(p)=='toc 1')
        self.assertEqual(len(toc.xpath('.//w:r/w:tab',namespaces=NS)),1)
        self.assertTrue(alltext(toc).startswith('1 МЕТОД'))

    def test_bibliography_paragraph_matches_updated_word_settings(self):
        doc=self.doc();doc.add_paragraph('Описание [1, 2].');doc.add_heading('СПИСОК ЛИТЕРАТУРЫ',1)
        for value in ['1. Один источник.','2. Другой источник.']:
            p=doc.add_paragraph(value);pp=p._p.get_or_add_pPr()
            ind=E.SubElement(pp,W+'ind')
            for name,val in [('left','567'),('firstLine','300'),('leftChars','200')]:ind.set(W+name,val)
            spacing=E.SubElement(pp,W+'spacing');spacing.set(W+'after','120');spacing.set(W+'beforeLines','100')
        pkg=self.fix(doc)
        records=[p for p in pkg.body if alltext(p).endswith(('Один источник.','Другой источник.'))]
        self.assertEqual(len(records),2)
        for p in records:
            pp=p.find('w:pPr',NS)
            self.assertEqual(dict(pp.find('w:ind',NS).attrib),{W+'left':'709',W+'right':'0',W+'hanging':'709'})
            self.assertEqual(dict(pp.find('w:spacing',NS).attrib),{W+'before':'0',W+'after':'0',W+'line':'360',W+'lineRule':'auto'})
            self.assertEqual(pp.find('w:jc',NS).get(W+'val'),'both')
            self.assertEqual(pp.find('w:outlineLvl',NS).get(W+'val'),'9')
            self.assertEqual(pp.find('w:tabs/w:tab',NS).get(W+'pos'),'709')

    def test_equations_are_14pt_in_body_tables_and_controls(self):
        import copy
        doc=self.doc();m=E.Element(M+'oMath');fraction=E.SubElement(m,M+'f')
        control=E.SubElement(E.SubElement(fraction,M+'fPr'),M+'ctrlPr')
        E.SubElement(E.SubElement(control,W+'rPr'),W+'sz').set(W+'val','24')
        for name,value in [('num','x'),('den','y')]:
            r=E.SubElement(E.SubElement(fraction,M+name),M+'r')
            E.SubElement(E.SubElement(r,W+'rPr'),W+'sz').set(W+'val','24')
            E.SubElement(r,M+'t').text=value
        p=doc.add_paragraph('Выражение ');p._p.append(copy.deepcopy(m))
        table=doc.add_table(rows=2,cols=1);table.cell(0,0).text='Значение'
        table.cell(1,0).paragraphs[0]._p.append(copy.deepcopy(m))
        doc.add_paragraph()._p.append(copy.deepcopy(m))
        pkg=self.fix(doc)
        properties=pkg.document.xpath('.//m:r/w:rPr|.//m:ctrlPr/w:rPr',namespaces=NS)
        self.assertEqual(len(properties),9)
        self.assertTrue(all(rp.find('w:sz',NS).get(W+'val')=='28' for rp in properties))

    def test_all_tables_share_12pt_text_regardless_of_original_size(self):
        from docx.shared import Pt
        doc=self.doc()
        for original_size in (12,14):
            table=doc.add_table(rows=2,cols=2)
            for row in table.rows:
                for cell in row.cells:cell.paragraphs[0].add_run('Текст').font.size=Pt(original_size)
        pkg=self.fix(doc)
        tables=pkg.document.xpath('.//w:tbl',namespaces=NS)
        self.assertEqual(len(tables),2)
        for table in tables:
            sizes=table.xpath('.//w:r/w:rPr/w:sz/@w:val',namespaces=NS)
            self.assertTrue(sizes)
            self.assertEqual(set(sizes),{'24'})
