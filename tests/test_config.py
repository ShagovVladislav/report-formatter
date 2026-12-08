import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from reportfmt.engine import ROOT,load_rules


class ConfigTests(unittest.TestCase):
    def test_local_profile_and_explicit_override(self):
        base=json.loads((ROOT/'rules.json').read_text(encoding='utf-8'))
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);public=root/'rules.json';local=root/'rules.local.json'
            public.write_text(json.dumps(base),encoding='utf-8')
            personal={**base,'body_pt':15}
            with patch('reportfmt.engine.ROOT',root):
                self.assertEqual(load_rules()['body_pt'],14)
                local.write_text(json.dumps(personal),encoding='utf-8')
                self.assertEqual(load_rules()['body_pt'],15)
                self.assertEqual(load_rules(public)['body_pt'],14)
