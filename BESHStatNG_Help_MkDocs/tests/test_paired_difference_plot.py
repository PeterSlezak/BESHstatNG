from pathlib import Path
import csv
import unittest

ROOT = Path(__file__).resolve().parents[2]
DOCS = ROOT / 'BESHStatNG_Help_MkDocs/docs'


class PairedDifferenceDocumentationTests(unittest.TestCase):
    def test_worked_missing_pair_data_and_direction(self):
        with (DOCS / 'assets/data/paired-differences/missing-pairs.csv').open(encoding='utf-8') as stream:
            rows = list(csv.DictReader(stream))
        pairs = [(float(row['Before']), float(row['After'])) for row in rows if row['Before'] and row['After']]
        self.assertEqual([3, -2, 5, 2], [first - second for first, second in pairs])
        text = (DOCS / 'methods/paired-t-tests.md').read_text(encoding='utf-8')
        for phrase in ['starts **unchecked**', 'first input minus second input', 'Q1=0', 'median=2.5', 'Q3=4', 'No difference (0)', 'plot-only diagnostic', 'The plot is placed below the report']:
            self.assertIn(phrase, text)
        self.assertNotIn('### P-value and confidence interval', text)


if __name__ == '__main__':
    unittest.main()
