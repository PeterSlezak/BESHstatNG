"""Additive checks for approved development-source documentation; old guards unchanged."""
from pathlib import Path
import copy
import subprocess
import sys
import tempfile
import unittest

HELP = Path(__file__).resolve().parents[1]
ROOT = HELP.parent
sys.path.insert(0, str(HELP))
import generate_udf_docs_v2 as generator
from authorized_udf_contract import AUTHORIZED_EXPORTS, ADDITIVE_EXPORTS


class DevelopmentNumericalDocumentationTests(unittest.TestCase):
    def test_prose_overrides_preserve_export_names_parameters_and_returns(self):
        docs = [doc for p in (ROOT/'BESHstatNG/src/ExcelUDFs').rglob('*.vb')
                for doc in generator.parse_udfs_from_vb(p)]
        before = {d.excel_name: (d.category, copy.deepcopy(d.params), d.returns) for d in docs}
        generator._apply_numerical_notes(docs, HELP/'docs/_meta/udf_numerical_notes.yml')
        self.assertEqual(before, {d.excel_name: (d.category, d.params, d.returns) for d in docs})
        self.assertEqual(set(AUTHORIZED_EXPORTS), set(before))
        self.assertEqual(AUTHORIZED_EXPORTS, {d.excel_name: d.category for d in docs})
        by_name = {d.excel_name: d for d in docs}
        # These accepted additions have no XML param/returns prose. Actual CLR
        # arguments/defaults/attributes are independently guarded in the legacy
        # authorized worksheet registration fixture, rather than invented here.
        for name in ADDITIVE_EXPORTS:
            self.assertEqual([], by_name[name].params)
            self.assertEqual('', by_name[name].returns)
        self.assertIn('P(U1 >= u1_observed)', by_name['BESH.NP.MW_P_EXACT'].remarks)
        self.assertIn('probability-ordering', by_name['BESH.NP.MW_P_EXACT'].remarks)
        self.assertIn('max(0,abs(S)-0.5)^2/V', by_name['BESH.CT.MANTEL_HAENSZEL'].remarks)
        odds = ' '.join(by_name['BESH.CT.ODDS_RATIO'].remarks.split())
        self.assertIn('OR=ad/(bc)', odds)
        self.assertIn('cross-product ratio rather than a conditional likelihood estimate.', odds)
        self.assertIn('Conditional mid-p endpoints invert fixed-margin noncentral hypergeometric mid-p tails.', odds)
        self.assertIn('does not guarantee uniform nominal conditional coverage.', odds)
        self.assertIn('match the conditional mid-p definition and check the reported support and work limits.', odds)
        self.assertIn('without a substituted finite confidence limit.', odds)
        self.assertIn('Woolf interval retains its separate log-normal definition.', odds)
        self.assertIn('does not add a Rosenbaum', by_name['BESH.PS.TABLE'].remarks)

    def test_override_cannot_create_export_or_change_parameters(self):
        with tempfile.TemporaryDirectory() as folder:
            p = Path(folder)/'notes.yml'
            p.write_text('BESH.NOT_EXPORTED:\n  remarks: wrong\n', encoding='utf8')
            with self.assertRaises(ValueError):
                generator._apply_numerical_notes([], p)
            doc = generator.UdfDoc('BESH.EXAMPLE', 'test', '', None, '', [], '', '', '')
            p.write_text('BESH.EXAMPLE:\n  params: changed\n', encoding='utf8')
            with self.assertRaises(ValueError):
                generator._apply_numerical_notes([doc], p)

    def test_canonical_regeneration_matches_without_writing(self):
        before = {p: p.read_bytes() for p in (HELP/'docs/udf').glob('*.md')}
        command = [sys.executable, '-B', str(HELP/'generate_udf_docs_v2.py'),
                   '--udfs-dir', str(ROOT/'BESHstatNG/src/ExcelUDFs'),
                   '--output-dir', str(HELP/'docs/udf'), '--docs-root', str(HELP/'docs'),
                   '--method-links-yaml', str(HELP/'udf_method_links.yml'),
                   '--methods-yml', str(HELP/'docs/_meta/methods.yml'), '--check']
        result = subprocess.run(command, capture_output=True, text=True)
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertEqual(before, {p: p.read_bytes() for p in before})

    def test_method_disclosures_match_bounded_source_choices(self):
        mh = (HELP/'docs/methods/mantel-haenszel-test.md').read_text(encoding='utf8')
        mw = (HELP/'docs/methods/mann-whitney-test.md').read_text(encoding='utf8')
        psm = (HELP/'docs/methods/propensity-score-matching.md').read_text(encoding='utf8')
        odds = (HELP/'docs/methods/2x2-table.md').read_text(encoding='utf8')
        self.assertIn('7/45', mh)
        self.assertIn('both tails include', mw.lower())
        self.assertIn('zero-tie-variance', mw)
        self.assertIn('16 recorded representable', psm)
        self.assertIn('no dedicated exported Rosenbaum', psm)
        self.assertIn('Four known highly unequal endpoint', odds)


if __name__ == '__main__':
    unittest.main()
