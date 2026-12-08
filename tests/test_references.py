import unittest
from reportfmt.references import normalize_web,record_text


class ReferenceTests(unittest.TestCase):
    def test_exact_requested_style_is_stable(self):
        expected='pandas.read_excel [Электронный ресурс] // pandas URL: https://pandas.pydata.org/docs/reference/api/pandas.read_excel.html (дата обращения: 2026.10.03).'
        record={'title':'pandas.read_excel','site':'pandas','url':'https://pandas.pydata.org/docs/reference/api/pandas.read_excel.html','accessed':'2026.10.03'}
        self.assertEqual(record_text(record),expected)
        self.assertEqual(normalize_web(expected)[0],expected)

    def test_print_and_additional_information_preserved(self):
        self.assertEqual(normalize_web('Иванов И. Книга. Москва, 2020.')[0],'Иванов И. Книга. Москва, 2020.')
        value,_=normalize_web('Pandoc. User’s Guide. URL: https://pandoc.org/MANUAL.html (дата обращения: 2026-10-03). Раздел 2.')
        self.assertIn('User’s Guide [Электронный ресурс] // Pandoc URL:',value)
        self.assertTrue(value.endswith('Раздел 2'))

    def test_bad_metadata_is_rejected(self):
        with self.assertRaises(ValueError):record_text({'title':'A','site':'B','url':'https://example.com','accessed':'invalid'})
        with self.assertRaises(ValueError):record_text({'title':'A','url':'https://example.com'})
