"""reproducible, metadata-only VB source projection."""
from __future__ import annotations
import re
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[3]
TOOLS = ROOT / 'BESHstatNG/tools'
sys.path.insert(0, str(TOOLS))
import generate_analysis_metadata as generator  # noqa: E402
from validate_methods_catalog import _load_yaml  # noqa: E402


class GenerateAnalysisMetadataTests(unittest.TestCase):
    def test_generated_metadata_is_current_and_stable(self):
        expected = (ROOT / generator.OUTPUT_REL).read_text(encoding='utf-8')
        self.assertEqual(expected, generator.render_catalog(ROOT))
        self.assertEqual(expected, generator.render_catalog(ROOT))
        self.assertIn('New AnalysisMethodMetadata("OneWayANOVA", "anova.oneway"', expected)
        self.assertIn('New AnalysisMethodMetadata("KruskalWallisTest", "nonparametric.kruskal-wallis"', expected)
        self.assertNotIn('GetType(OneWayAnovaAnalysisOptions)', expected)
        methods, pages = expected.split('Public Shared ReadOnly Property Pages')
        metadata = _load_yaml(ROOT / generator.YAML_REL)
        self.assert_records(methods, metadata['methods'] + metadata['officeMethods'], 'methods/')
        self.assert_records(pages, metadata['pages'], '')

    def assert_records(self, source, authored, prefix):
        actual = re.findall(r'New AnalysisMethodMetadata\("([^"]+)", (Nothing|"[^"]+"), .*?, "([^"\n]+)"\)', source)
        expected = [(record['key'], f'"{record["analysisId"]}"' if record.get('analysisId') else 'Nothing',
                     f'https://www.beshstat.eu/beshstatng/help/latest/{prefix}{record["slug"]}/')
                    for record in authored]
        self.assertEqual(expected, actual)

    def test_metadata_check_detects_missing_reordered_remapped_and_duplicate_records(self):
        metadata = _load_yaml(ROOT / generator.YAML_REL)
        ordered = metadata['methods'] + metadata['officeMethods']
        method_source = (ROOT / generator.OUTPUT_REL).read_text(encoding='utf-8').split(
            'Public Shared ReadOnly Property Pages', 1)[0]
        records = [line for line in method_source.splitlines() if 'New AnalysisMethodMetadata("' in line]
        for changed in (records[1:], [records[1], records[0], *records[2:]],
                        [records[0].replace('contingency.two-by-two', 'contingency.rxc'), *records[1:]],
                        [*records, records[0]]):
            with self.subTest(first=changed[0], count=len(changed)), self.assertRaises(AssertionError):
                self.assert_records('\n'.join(changed), ordered, 'methods/')

    def test_generator_check_mode_succeeds_then_detects_stale_output(self):
        proc = subprocess.run([sys.executable, str(TOOLS / 'generate_analysis_metadata.py'), '--check'],
                              capture_output=True, text=True, check=False)
        self.assertEqual(0, proc.returncode, proc.stdout + proc.stderr)
        # Pure check: a nonmatching file must fail without changing that file.
        with tempfile.TemporaryDirectory() as temp:
            wrong = Path(temp) / 'GeneratedMethodMetadata.vb'
            wrong.write_text('stale', encoding='utf-8')
            proc = subprocess.run([sys.executable, str(TOOLS / 'generate_analysis_metadata.py'),
                                   '--check', '--output', str(wrong)],
                                  capture_output=True, text=True, check=False)
            self.assertNotEqual(0, proc.returncode)
            self.assertEqual('stale', wrong.read_text(encoding='utf-8'))

    def test_vb_escaping_and_plain_text_description(self):
        self.assertEqual('"Title ""quoted"""', generator._vb_literal('Title "quoted"'))
        self.assertEqual('Nothing', generator._vb_literal(None))
        self.assertEqual('Includes: A B', generator._plain_description('**Includes:** A  \nB'))


if __name__ == '__main__':
    unittest.main()
