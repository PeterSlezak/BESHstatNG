"""worked downloads, managed wiring and strict generated Help links."""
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
spec = importlib.util.spec_from_file_location('friedman_sum_rank_reference', ROOT / 'scripts/friedman-sum-ranks50-reference.py')
sum_rank_reference = importlib.util.module_from_spec(spec)
spec.loader.exec_module(sum_rank_reference)


class FriedmanSumRanksDocumentationTests(unittest.TestCase):
    def test_downloads_match_independent_average_ranks_and_documented_tables(self):
        worked = sum_rank_reference.reference('friedman-sum-ranks.csv')
        missing = sum_rank_reference.reference('friedman-sum-ranks-missing.csv')
        self.assertEqual([8.5, 8, 7.5], worked['sums'])
        self.assertEqual([2.125, 2, 1.875], worked['means'])
        self.assertEqual(24, worked['total'])
        self.assertEqual([1, 3, 4], missing['admitted_blocks'])
        self.assertEqual([6, 5.5, 6.5], missing['sums'])
        self.assertEqual(18, missing['total'])
        text = (HELP / 'docs/methods/friedman-test.md').read_text(encoding='utf-8-sig')
        for row in ('| A | 2.125 | 8.5 |', '| B | 2 | 8 |', '| C | 1.875 | 7.5 |',
                    'ascending', 'not native Excel screenshots', 'Use the Windows analysis report or the Office Nemenyi option', 'complete blocks', '#NUM!'):
            self.assertIn(row, text)

    def test_actual_gui_and_udf_consumers_use_shared_report_without_new_exports(self):
        ui = (ROOT / 'BESHstatNG/src/UI/Ui0OneRefeditMulticol.vb').read_text(encoding='utf-8-sig')
        method = ui.split('Private Sub RunFriedman(')[1].split('End Sub')[0]
        self.assertIn('Dim runAlpha As Double = AppGlobals.DefaultAlpha', method)
        self.assertEqual(1, method.count('AppGlobals.DefaultAlpha'))
        self.assertIn('CreateFriedmanPreparation(data, runAlpha,', method)
        self.assertIn('New List(Of ResultTable)(prepared.Tables)', method)
        seam = ui.split('Friend Shared Function CreateFriedmanReports(')[1].split('End Function')[0]
        self.assertIn('FriedmanReportPolicy.CreateWithNemenyi(data.X, data.varNames, alpha)', seam)
        policy = (ROOT / 'BESHStat.Excel.Common/src/Results/FriedmanReportPolicy.vb').read_text()
        legacy = policy.split('Public Shared Function Create(')[1].split('End Function')[0]
        self.assertIn('test.wrapResults()', legacy)
        self.assertNotIn('Nemenyi', legacy)
        self.assertIn('PublishReport(res, box:=box, friedman:=', method)
        publisher = ui.split('Private Sub PublishReport(')[1].split('End Sub')[0]
        self.assertIn('CaptureReport(tables, worksheetInputNotice, drawings, box, inputContextCheck)', publisher)
        capture = ui.split('Private Sub CaptureReport(')[1].split('End Sub')[0]
        self.assertIn('StatisticalOutputSession.DescribeTables(tables)', capture)
        self.assertIn('StatisticalOutputSession.PublishTables(Me, tables,', capture)
        udf = (ROOT / 'BESHstatNG/src/ExcelUDFs/NonparametricUDFs.vb').read_text(encoding='utf-8-sig')
        method = udf.split('Public Function FRIEDMAN_MCP(')[1].split('End Function')[0]
        self.assertIn('PrepareFriedmanComparisonForUdf(tables(2))', method)
        self.assertIn('PrepareFriedmanComparisonForUdf(tables(3))', method)
        self.assertNotIn('tables(1)', method)
        meta = (HELP / 'docs/_meta/methods.yml').read_text(encoding='utf-8-sig')
        self.assertIn('Mean Rank and Sum Rank (within-block average ranks over admitted complete blocks)', meta)

    def test_latest_strict_build_and_affected_local_links(self):
        with tempfile.TemporaryDirectory(prefix='beshstatng-friedman-sum-ranks-help-') as folder:
            site = Path(folder) / 'site'
            built = subprocess.run([sys.executable, '-B', '-m', 'mkdocs', 'build', '--strict',
                                    '-f', str(HELP / 'mkdocs.latest.yml'), '--site-dir', str(site)],
                                   cwd=ROOT, capture_output=True, text=True, timeout=120)
            self.assertEqual(0, built.returncode, built.stdout + built.stderr)
            for slug in ('methods/friedman-test', 'data-selection', 'implementation-notes', 'whats-new'):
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
                    if parts.fragment and target.suffix == '.html':
                        anchors = Links()
                        anchors.feed(target.read_text(encoding='utf-8'))
                        self.assertIn(unquote(parts.fragment), anchors.ids, f'{slug}: {link}')


if __name__ == '__main__':
    unittest.main()
