from pathlib import Path
import csv
import unittest

DOCS = Path(__file__).resolve().parents[1] / 'docs'


class HistogramBreakDocumentationTests(unittest.TestCase):
    def test_example_partition_and_group_totals(self):
        with (DOCS / 'assets/data/raw-histogram/eight-values.csv').open(encoding='utf-8') as stream:
            rows = list(csv.DictReader(stream))
        edges = [0, 1.75, 3.5, 5.25, 7]
        counts = {group: [0] * 4 for group in ['A', 'B']}
        for row in rows:
            value = float(row['Value'])
            admitted = [i for i in range(4) if edges[i] <= value < edges[i + 1] or i == 3 and value == edges[-1]]
            self.assertEqual(1, len(admitted))
            counts[row['Group']][admitted[0]] += 1
        self.assertEqual([1, 1, 1, 1], counts['A'])
        self.assertEqual(counts['A'], counts['B'])
        self.assertEqual([2, 2, 2, 2], [a + b for a, b in zip(counts['A'], counts['B'])])

    def test_modes_rules_limits_and_udf_usage_are_explicit(self):
        ordinary = (DOCS / 'methods/histogram.md').read_text(encoding='utf-8')
        categorical = (DOCS / 'methods/categorical-histogram.md').read_text(encoding='utf-8')
        for phrase in ['starts **On**', 'roundEven', 'Scott', 'Freedman', '10,000 bins', 'last interval closed on the right', 'raw Sturges', 'FALSE', 'compare the reported edges and bin counts']:
            self.assertIn(phrase, ordinary)
        for phrase in ['once from pooled admitted values', 'nominal width', 'Comparative horizontal', 'Comparative vertical', 'Mann–Whitney', 'collapsed boundaries and nonfinite geometry can produce a diagnostic']:
            self.assertIn(phrase, categorical)


if __name__ == '__main__':
    unittest.main()
