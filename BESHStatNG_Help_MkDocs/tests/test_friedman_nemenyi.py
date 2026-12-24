"""independently calculated downloads, Help/scaling and built local links."""
import csv
import importlib.util
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from urllib.parse import unquote, urlsplit
from test_violin_connections import Links

ROOT = Path(__file__).resolve().parents[2]
HELP = ROOT / 'BESHStatNG_Help_MkDocs'
DATA = HELP / 'docs/assets/data/021friedman'
spec = importlib.util.spec_from_file_location('friedman_nemenyi_reference', ROOT / 'scripts/friedman-nemenyi51-reference.py')
reference = importlib.util.module_from_spec(spec)
spec.loader.exec_module(reference)


class FriedmanNemenyiDocumentationTests(unittest.TestCase):
    def test_downloaded_inputs_and_pair_results_reproduce_ascending_average_ranks(self):
        expected = list(csv.DictReader((DATA / 'friedman-nemenyi-reference.csv').open()))
        for name in ['four', 'mixed']:
            with (DATA / f'friedman-nemenyi-{name}.csv').open() as stream:
                reader = csv.reader(stream)
                self.assertEqual(['A', 'B', 'C', 'D'], next(reader))
                x = [[float(v) for v in row] for row in reader]
            self.assertEqual(reference.worked_fixtures()[name], x)
            sums = list(map(sum, zip(*[reference.ranks(row) for row in x])))
            self.assertEqual(120, sum(sums))
            scale = (20 / 144)**0.5
            for row in [r for r in expected if r['case'] == name]:
                difference = (sums[int(row['i'])-1]-sums[int(row['j'])-1])/12
                self.assertEqual(difference, float(row['difference']))
                self.assertAlmostEqual(abs(difference)/scale, float(row['q']), places=13)
                self.assertAlmostEqual(reference.probability(float(row['q']), 4), float(row['p']), places=12)
                self.assertEqual(abs(difference)>float(row['cd']), row['reject']=='True')

    def test_help_records_scaling_decisions_ties_limits_and_actual_worked_values(self):
        text = (HELP / 'docs/methods/friedman-test.md').read_text(encoding='utf-8-sig')
        for phrase in ['12b', 'single-step', 'untied-null variance', 'Equality', 'not evidence of equivalence',
                       '3–200', 'not native Excel screenshots', '1.3539986304310878', '1.6408270029323284', '0.022956481312534898']:
            self.assertIn(phrase, text)
        rows = list(csv.DictReader((DATA / 'friedman-nemenyi-reference.csv').open()))
        selected = [r for r in rows if r['case']=='mixed' and r['i']=='1' and r['j']=='3']
        self.assertEqual(['True', 'False'], [r['reject'] for r in selected])

    def test_strict_latest_build_and_all_affected_links_and_downloads(self):
        with tempfile.TemporaryDirectory(prefix='beshstatng-friedman-nemenyi-help-') as folder:
            site = Path(folder) / 'site'
            built = subprocess.run([sys.executable, '-B', '-m', 'mkdocs', 'build', '--strict', '-f',
                                    str(HELP / 'mkdocs.latest.yml'), '--site-dir', str(site)],
                                   cwd=ROOT, capture_output=True, text=True, timeout=120)
            self.assertEqual(0, built.returncode, built.stdout+built.stderr)
            for slug in ['methods/friedman-test', 'data-selection', 'implementation-notes', 'whats-new']:
                page = site / slug / 'index.html'
                parser = Links()
                parser.feed(page.read_text(encoding='utf-8'))
                for link in parser.links:
                    parts = urlsplit(link)
                    if parts.scheme or parts.netloc or parts.path.startswith('/'):
                        continue
                    target = (page.parent / unquote(parts.path)).resolve() if parts.path else page
                    if target.is_dir():
                        target /= 'index.html'
                    self.assertTrue(target.is_file(), f'{slug}: {link}')
                    if parts.fragment and target.suffix=='.html':
                        anchors = Links()
                        anchors.feed(target.read_text(encoding='utf-8'))
                        self.assertIn(unquote(parts.fragment), anchors.ids, f'{slug}: {link}')


if __name__ == '__main__':
    unittest.main()
