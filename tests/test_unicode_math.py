import tempfile
import unittest
from pathlib import Path
from docx import Document
from lxml import etree as E
from reportfmt.engine import Package,process,NS,W,alltext
from reportfmt.unicode_math import to_latex

FORMULAS=[
 'E(J) = Σₚ (Jₚ − μ)²',
 'RMSE = √[Σₚ (Jₚ − Cₚ)² / K]',
 'F(k,l) = Σₓ Σᵧ I(x,y) exp[−2πi(kx + ly)/N]',
 'A = |F| / N²,     Aₗ = ln(1 + |F|),     r = √(fₓ² + fᵧ²)',
 'A = 2|X| / L,     P = 2|X|² / L²',
 'S′ = M · S,     z = БПФ⁻¹(S′)',
]


class UnicodeMathTests(unittest.TestCase):
    def test_inline_i_subscripts_and_inequality_are_one_equation(self):
        for fragments in [('для Iᵢ > zᵢ и',),('для I','ᵢ > z','ᵢ и')]:
            with self.subTest(fragments=fragments),tempfile.TemporaryDirectory()as tmp:
                root=Path(tmp);d=Document();d.add_heading('МЕТОД',1);p=d.add_paragraph()
                for part in fragments:p.add_run(part)
                source=root/'in.docx';out=root/'out.docx';d.save(source)
                result=process(source,out);pkg=Package(out)
                self.assertEqual(result['needs_fixes'],0,result['remaining'])
                equations=pkg.document.xpath('.//m:oMath',namespaces=NS)
                self.assertEqual(len(equations),1)
                self.assertEqual(alltext(equations[0]),'Ii > zi')
                self.assertEqual(equations[0].xpath('.//m:sSub/m:sub/m:r/m:t/text()',namespaces=NS),['i','i'])
                self.assertIn('для ',alltext(pkg.document));self.assertTrue(alltext(pkg.document).endswith(' и'))
                self.assertNotIn('ᵢ',alltext(pkg.document))
                self.assertEqual(process(out)['needs_fixes'],0)

    def test_shared_unicode_subscript_alphabet(self):
        with tempfile.TemporaryDirectory()as tmp:
            root=Path(tmp);d=Document();d.add_heading('МЕТОД',1)
            d.add_paragraph('Метки wᵢ, Aₗ, Bₖ, Cⱼ, Dᵣ, xᵤ и yᵥ.')
            source=root/'in.docx';out=root/'out.docx';d.save(source)
            result=process(source,out);pkg=Package(out)
            self.assertEqual(result['needs_fixes'],0,result['remaining'])
            self.assertEqual(len(pkg.document.xpath('.//m:sSub',namespaces=NS)),7)
            self.assertFalse(any(c in alltext(pkg.document)for c in 'ᵢₗₖⱼᵣᵤᵥ'))

    def test_rmse_structure_number_and_fragmented_runs(self):
        for separator in ('',' ', '\\'):
            with self.subTest(separator=separator),tempfile.TemporaryDirectory() as tmp:
                root=Path(tmp);d=Document();d.add_heading('МЕТОД',1)
                p=d.add_paragraph()
                for part in ['RMSE = √[Σ','ₚ (Jₚ − C','ₚ)² / K]',separator+'(2)']:p.add_run(part)
                source=root/'in.docx';out=root/'out.docx';d.save(source);before=source.read_bytes()
                result=process(source,out)
                self.assertEqual(source.read_bytes(),before)
                self.assertEqual(result['needs_fixes'],0,result['remaining'])
                self.assertFalse(any(i['code']=='plain_formula' for i in result['remaining']))
                pkg=Package(out);math=pkg.document.xpath('.//m:oMath',namespaces=NS)
                self.assertEqual(len(math),1)
                self.assertTrue(math[0].xpath('.//m:rad//m:f',namespaces=NS))
                self.assertTrue(math[0].xpath('.//m:nary',namespaces=NS))
                self.assertEqual(len(math[0].xpath('.//m:sSub',namespaces=NS)),2)
                self.assertTrue(math[0].xpath('.//m:sSup',namespaces=NS))
                self.assertIn('(2)',alltext(pkg.document))
                self.assertEqual(process(out)['needs_fixes'],0)
    def test_all_equations_from_uploaded_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);d=Document();d.add_heading('МЕТОД',1)
            for i,formula in enumerate(FORMULAS,1):
                p=d.add_paragraph();r=p.add_run(formula);r._r.insert(0,E.Element(W+'tab'))
                r=p.add_run(f'({i})');r._r.insert(0,E.Element(W+'tab'))
            source=root/'in.docx';out=root/'out.docx';d.save(source)
            result=process(source,out);pkg=Package(out)
            self.assertEqual(result['needs_fixes'],0,result['remaining'])
            self.assertFalse(any(i['code'] in ('plain_formula','math_conversion') for i in result['remaining']))
            self.assertEqual(len(pkg.document.xpath('.//m:oMath',namespaces=NS)),6)
            for i in range(1,7):self.assertIn(f'({i})',alltext(pkg.document))
    def test_scope_and_plain_text_not_misinterpreted(self):
        self.assertIn(r'\sqrt{\frac{',to_latex('RMSE = √[Σₚ (Jₚ − Cₚ)² / K]'))
        with self.assertRaises(ValueError):to_latex('RMSE = √[x + 1')
        with self.assertRaises(ValueError):to_latex('RMSE показывает качество')
        with tempfile.TemporaryDirectory()as tmp:
            root=Path(tmp);d=Document();d.add_heading('ВВЕДЕНИЕ',1)
            d.add_paragraph('Чем меньше RMSE, тем ближе результат к эталону.')
            d.add_paragraph('RMSE = √[Σₚ (Jₚ − Cₚ)² / K (2)')
            source=root/'in.docx';out=root/'out.docx';d.save(source);process(source,out)
            pkg=Package(out)
            self.assertIn('Чем меньше RMSE, тем ближе результат к эталону.',alltext(pkg.document))
