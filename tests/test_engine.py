import copy
import hashlib
import json
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from lxml import etree as E

from reportfmt.engine import NS,W,M,Package,process,round_text,ROOT


class EngineTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name)
    def tearDown(self):self.tmp.cleanup()
    def fixture(self):
        d=Document();d.add_heading('1 ВВЕДЕНИЕ',1);return d
    def save_fix(self,d):
        source=self.root/'source.docx';output=self.root/'out.docx';d.save(source)
        result=process(source,output);return source,output,result
    def test_rounding_protects_identifiers(self):
        s='0.9834; 0,7112. Python 3.13.5; 29.10.2026; https://a.ru/0.7777; Te-gl_0010.jpg'
        value,_=round_text(s)
        self.assertIn('0,983; 0,711.',value)
        for x in ['3.13.5','29.10.2026','https://a.ru/0.7777','Te-gl_0010.jpg']:self.assertIn(x,value)
        self.assertEqual(round_text('0,0005')[0],'0,001')
        self.assertEqual(round_text('0.0004')[0],'0.0004')
    def test_short_decimals_are_not_zero_padded(self):
        value,skipped=round_text('0,5; 0.12; 1,20; 1.200; 0,12345; 0.1200; -2.5; 7')
        self.assertEqual(value,'0,5; 0,12; 1,20; 1,200; 0,123; 0,120; -2,5; 7')
        self.assertEqual(skipped,[])
        self.assertEqual(round_text('1.2',places=2)[0],'1,2')
        self.assertEqual(round_text('1.245',places=2)[0],'1,25')

    def test_short_decimals_in_text_table_and_equation(self):
        from reportfmt.engine import alltext
        d=self.fixture();d.add_paragraph('Числа 0,5; 0.12; 0,12345.')
        table=d.add_table(rows=2,cols=1);table.cell(0,0).text='Значение'
        table.cell(1,0).text='0,5; 0.12; 0,12345'
        p=d.add_paragraph('Выражение ');m=E.SubElement(p._p,M+'oMath')
        r=E.SubElement(m,M+'r');E.SubElement(r,M+'t').text='x = 0.5 + 0.12 + 0.12345'
        _,out,result=self.save_fix(d);pkg=Package(out)
        self.assertEqual(result['needs_fixes'],0,result['remaining'])
        self.assertIn('0,5; 0,12; 0,123',alltext(pkg.document))
        self.assertIn('0,5; 0,12; 0,123',alltext(pkg.document.find('.//w:tbl',NS)))
        self.assertIn('0,5 + 0,12 + 0,123',alltext(pkg.document.find('.//m:oMath',NS)))
        self.assertNotIn('0,500',alltext(pkg.document))
        self.assertNotIn('0,120',alltext(pkg.document))

    def test_fragmented_number_and_reference(self):
        d=self.fixture();p=d.add_paragraph();p.add_run('Отклик 0.98');p.add_run('34, источник [');p.add_run('2]')
        d.add_heading('СПИСОК ЛИТЕРАТУРЫ',1)
        d.add_paragraph('1. Не используется');d.add_paragraph('2. Используется')
        _,out,result=self.save_fix(d);doc=Document(out)
        self.assertIn('0,983',doc.paragraphs[1].text)
        self.assertIn('[1]',doc.paragraphs[1].text)
        self.assertFalse(any('Не используется' in p.text for p in doc.paragraphs))
        self.assertEqual(result['errors'],0)
    def test_original_and_media_preserved(self):
        d=self.fixture();d.add_paragraph('Число 0,12345.')
        src=self.root/'source.docx';out=self.root/'out.docx';d.save(src)
        with ZipFile(src,'a') as z:z.writestr('word/media/test.bin',b'unchanged-media')
        before=src.read_bytes();process(src,out)
        self.assertEqual(src.read_bytes(),before)
        with ZipFile(src) as a,ZipFile(out) as b:
            self.assertEqual(a.read('word/media/test.bin'),b.read('word/media/test.bin'))
            self.assertEqual(a.read('word/_rels/document.xml.rels'),b.read('word/_rels/document.xml.rels'))
        with self.assertRaises(ValueError):process(src,src,overwrite=True)
    def test_native_math_and_spacers(self):
        d=self.fixture();d.add_paragraph('Индекс F1 и Gₓ² в тексте.')
        p=d.add_paragraph();math=E.Element(M+'oMath');r=E.SubElement(math,M+'r');E.SubElement(r,M+'t').text='F1 = 0.9834';p._p.append(math)
        d.add_paragraph('Продолжение.')
        _,out,_=self.save_fix(d);pkg=Package(out);b=list(pkg.body)
        self.assertGreaterEqual(len(pkg.document.xpath('.//m:sSub',namespaces=NS)),3)
        formulas=pkg.document.xpath('.//w:p[m:oMath]',namespaces=NS)
        display=[p for p in formulas if '(' in ''.join(p.xpath('./w:r/w:t/text()',namespaces=NS))][0]
        self.assertEqual(display.find('w:pPr/w:spacing',NS).get(W+'before'),'0')
        for adjacent in [display.getprevious(),display.getnext()]:
            self.assertEqual(adjacent.find('w:pPr/w:spacing',NS).get(W+'line'),'240')
        self.assertIn('0,983',''.join(display.xpath('.//m:t/text()',namespaces=NS)))
    def test_assignment_removed_with_citation(self):
        d=self.fixture();d.add_paragraph('Задание [3], методы [2, 1–2].')
        d.add_heading('СПИСОК ЛИТЕРАТУРЫ',1)
        for v in ['1. Один','2. Два','3. Задание к лабораторной работе 4']:d.add_paragraph(v)
        _,out,_=self.save_fix(d);doc=Document(out)
        self.assertFalse(any('Задание к лабораторной' in p.text for p in doc.paragraphs))
        self.assertIn('[1, 2]',doc.paragraphs[1].text)
    def test_missing_source_not_deleted(self):
        d=self.fixture();d.add_paragraph('Ссылка [9].');d.add_heading('СПИСОК ЛИТЕРАТУРЫ',1);d.add_paragraph('1. Один')
        _,out,result=self.save_fix(d)
        self.assertGreater(result['errors'],0)
        self.assertIn('[9]',Document(out).paragraphs[1].text)
    def test_idempotent(self):
        d=self.fixture();d.add_paragraph('Метрика F1 = 0.9834 [2].')
        d.add_heading('2.1 Анализ',2);d.add_paragraph('Текст.')
        d.add_heading('СПИСОК ЛИТЕРАТУРЫ',1);d.add_paragraph('1. Лишнее');d.add_paragraph('2. Нужное')
        _,out,result=self.save_fix(d)
        self.assertEqual(result['needs_fixes'],0,result['remaining'])
        self.assertEqual(process(out)['needs_fixes'],0)
    def test_tracked_changes_rejected(self):
        d=self.fixture();p=d.add_paragraph();p._p.append(E.Element(W+'ins'))
        path=self.root/'tracked.docx';d.save(path)
        self.assertGreater(process(path)['errors'],0)
        with self.assertRaises(ValueError):process(path,self.root/'out.docx')
    def test_inline_code_not_rounded_or_cited(self):
        d=self.fixture();p=d.add_paragraph('Описание [1]. Код: ')
        r=p.add_run('a[9], F1 = 0.12345')
        rp=E.SubElement(r._r,W+'rPr');E.SubElement(rp,W+'rStyle').set(W+'val','VerbatimChar')
        d.add_heading('СПИСОК ЛИТЕРАТУРЫ',1);d.add_paragraph('1. Источник')
        _,out,result=self.save_fix(d)
        self.assertEqual(result['errors'],0)
        self.assertIn('a[9], F1 = 0.12345',Document(out).paragraphs[1].text)
    def test_table_unit_is_not_numbered_equation(self):
        d=self.fixture();table=d.add_table(rows=2,cols=2)
        table.cell(0,0).text='Высота';p=table.cell(0,1).paragraphs[0]
        m=E.SubElement(p._p,M+'oMath');r=E.SubElement(m,M+'r');E.SubElement(r,M+'t').text='Å−1'
        _,out,result=self.save_fix(d)
        self.assertEqual(result['needs_fixes'],0,result['remaining'])
        self.assertNotIn('(1)',Document(out).tables[0].cell(0,1).text)

    def test_table_header_regular_and_image_gaps(self):
        d=self.fixture();table=d.add_table(rows=2,cols=2)
        table.cell(0,0).text='Параметр';table.cell(0,0).paragraphs[0].runs[0].bold=True
        d.add_paragraph('Перед рисунком.');d.add_picture(str(ROOT/'examples/gradient.png'))
        d.add_paragraph('');d.add_paragraph('Рисунок 1 - Шкала');d.add_paragraph('После рисунка.')
        _,out,result=self.save_fix(d);pkg=Package(out)
        self.assertEqual(result['needs_fixes'],0,result['remaining'])
        for r in pkg.document.xpath('.//w:tbl/w:tr[1]//w:r',namespaces=NS):
            self.assertEqual(r.find('w:rPr/w:b',NS).get(W+'val'),'0')
        p=pkg.document.xpath('.//w:p[w:r/w:drawing]',namespaces=NS)[0]
        self.assertIn('Рисунок 1',''.join(p.getnext().xpath('.//w:t/text()',namespaces=NS)))
        for spacer in [p.getprevious(),p.getnext().getnext()]:
            self.assertFalse(''.join(spacer.xpath('.//w:t/text()',namespaces=NS)).strip())
            self.assertEqual(spacer.find('w:pPr/w:spacing',NS).get(W+'line'),'240')
        self.assertTrue(pkg.document.xpath('.//w:tbl/w:tr[1]/w:trPr/w:tblHeader',namespaces=NS))

    def test_legacy_web_reference_and_date_preserved(self):
        d=self.fixture();d.add_paragraph('Источник [2].');d.add_heading('СПИСОК ЛИТЕРАТУРЫ',1)
        d.add_paragraph('1. Лишнее')
        d.add_paragraph('2. pandas. Документация. URL: https://pandas.pydata.org/docs/reference/api/pandas.read_excel.html (дата обращения: 03.10.2026).')
        _,out,result=self.save_fix(d)
        self.assertEqual(result['needs_fixes'],0,result['remaining'])
        value=Document(out).paragraphs[-1].text
        self.assertIn('pandas.read_excel [Электронный ресурс] // pandas URL:',value)
        self.assertIn('(дата обращения: 2026.10.03).',value)

    def test_fragmented_web_reference_and_heading_in_table_stable(self):
        d=self.fixture();d.add_paragraph('Описание [1].')
        table=d.add_table(rows=2,cols=1);p=table.cell(0,0).paragraphs[0]
        p.style='Heading 2';p.add_run('Результаты')
        d.add_heading('СПИСОК ЛИТЕРАТУРЫ',1);p=d.add_paragraph()
        for value in ['1. SciPy. Savgol_filter. URL: ','https://docs.scipy.org/doc/scipy/reference/generated/','scipy.signal.savgol_filter.html',' (дата обращения: 22.11.2026).']:p.add_run(value)
        _,out,result=self.save_fix(d)
        self.assertEqual(result['needs_fixes'],0,result['remaining'])
        self.assertIn('scipy.signal.savgol_filter [Электронный ресурс] // SciPy',Document(out).paragraphs[-1].text)


if __name__=='__main__':unittest.main()
