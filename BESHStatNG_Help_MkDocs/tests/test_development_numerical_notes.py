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


class DevelopmentNumericalDocumentationTests(unittest.TestCase):
    def test_prose_overrides_preserve_export_names_parameters_and_returns(self):
        docs = [doc for p in (ROOT/'BESHstatNG/src/ExcelUDFs').rglob('*.vb')
                for doc in generator.parse_udfs_from_vb(p)]
        before = {d.excel_name: (d.category, copy.deepcopy(d.params), d.returns) for d in docs}
        generator._apply_numerical_notes(docs, HELP/'docs/_meta/udf_numerical_notes.yml')
        self.assertEqual(before, {d.excel_name: (d.category, d.params, d.returns) for d in docs})
        self.assertEqual(272, len(before))  # Original 268 guard remains untouched and fails separately.
        by_name = {d.excel_name: d for d in docs}
        self.assertIn('P(U1 >= u1_observed)', by_name['BESH.NP.MW_P_EXACT'].remarks)
        self.assertIn('probability-ordering', by_name['BESH.NP.MW_P_EXACT'].remarks)
        self.assertIn('max(0,abs(S)-0.5)^2/V', by_name['BESH.CT.MANTEL_HAENSZEL'].remarks)
        self.assertIn('not Fisher', by_name['BESH.CT.ODDS_RATIO'].remarks)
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
