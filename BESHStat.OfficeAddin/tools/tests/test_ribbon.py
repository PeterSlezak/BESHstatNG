import importlib.util
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import struct

TOOL=Path(__file__).resolve().parents[1]/'generate_ribbon.py'
spec=importlib.util.spec_from_file_location('ribbon',TOOL);ribbon=importlib.util.module_from_spec(spec);spec.loader.exec_module(ribbon)

class RibbonTests(unittest.TestCase):
    def test_generated_outputs_are_reproducible(self):
        subprocess.run([sys.executable,'-B',str(TOOL),'--check'],check=True,capture_output=True)
    def test_every_occurrence_and_catalog_key_is_reconciled(self):
        result=ribbon.inventory();self.assertEqual(84,result['summary']['buttons']);self.assertEqual(79,result['summary']['methodOccurrences'])
        self.assertEqual(76,result['summary']['methods']);self.assertEqual(12,result['summary']['categories']);self.assertEqual(5,result['summary']['utilities'])
        self.assertEqual(3,len(result['repeatedMethods']));self.assertEqual([],result['unknownIds']);self.assertEqual([],result['omissions'])
    def test_unknown_ribbon_button_is_rejected(self):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)/'ribbon.xml';path.write_text(ribbon.RIBBON.read_text(encoding='utf-8-sig').replace('btm1_1Normaility','unknown-ribbon'),encoding='utf-8')
            with self.assertRaisesRegex(ValueError,'Unmapped'):ribbon.inventory(path)
    def test_callback_mismatch_is_rejected(self):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)/'ribbon.xml';path.write_text(ribbon.RIBBON.read_text(encoding='utf-8-sig').replace('OnbtmNormalityTestsPressed','UnknownCallback'),encoding='utf-8')
            with self.assertRaisesRegex(ValueError,'Callback mismatch'):ribbon.inventory(path)
    def test_authored_omission_is_rejected(self):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)/'ribbon.xml';tree=ET.parse(ribbon.RIBBON);ns='{http://schemas.microsoft.com/office/2009/07/customui}'
            for node in tree.iter():
                for child in list(node):
                    if child.get('id')=='btn00_1About':node.remove(child)
            tree.write(path,encoding='utf-8')
            with self.assertRaisesRegex(ValueError,'absent in XML'):ribbon.inventory(path)
    def test_icons_are_valid_png_at_manifest_dimensions(self):
        for size in (16,32,80):
            raw=(ribbon.ROOT/f'BESHStat.OfficeAddin/wwwroot/icons/ribbon-{size}.png').read_bytes()
            self.assertEqual(b'\x89PNG\r\n\x1a\n',raw[:8]);self.assertEqual((size,size),struct.unpack('>II',raw[16:24]));self.assertTrue(raw.endswith(b'IEND\xaeB`\x82'))
    def test_only_supported_methods_and_working_utilities_enabled(self):
        rows=ribbon.inventory()['occurrences'];active=[r for r in rows if r['available']]
        self.assertEqual(36,len(active));self.assertFalse(next(r for r in rows if r['catalogKey']=='ExportChart')['available'])
        self.assertEqual({'anova.oneway','nonparametric.kruskal-wallis','descriptive.statistics','assumptions.normality-tests',
                          'assumptions.univariate-outliers','assumptions.homogeneity-of-variance','assumptions.symmetry','parametric.paired-t-test',
                          'nonparametric.wilcoxon-signed-rank','nonparametric.spearman-rank-correlation',
                          'nonparametric.kendall-rank-correlation','nonparametric.theil-sen-simple-regression',
                          'anova.oneway-repeated-measures','nonparametric.friedman','nonparametric.cochrans-q','nonparametric.skillings-mack',
                          'contingency.two-by-two','contingency.proportions','contingency.rxc','contingency.mantel-haenszel','agreement.passing-bablok','agreement.icc','agreement.deming','agreement.bland-altman',
                          'sample-size.log-rank','sample-size.cox-regression','sample-size.icc','sample-size.bland-altman',
                          'sample-size.independent-proportions','sample-size.paired-t-test','sample-size.single-proportion','sample-size.unpaired-t-test'},
                         {r['analysisId'] for r in active if r['kind']=='method'})
        paired = next(r for r in active if r['analysisId']=='parametric.paired-t-test')
        self.assertEqual(('PairedSingleSampleTTests','btm3_1PairedT','BeshPairedTTest'),
                         (paired['catalogKey'],paired['windowsId'],paired['function']))
        spearman = next(r for r in active if r['analysisId']=='nonparametric.spearman-rank-correlation')
        self.assertEqual(('SpearmanRankCorrelation','btm4_7Spearman','BeshSpearman'),
                         (spearman['catalogKey'],spearman['windowsId'],spearman['function']))
        for analysis, button, key, function in (
            ('nonparametric.kendall-rank-correlation', 'btm4_8Kendall', 'KendallSRankCorrelation', 'BeshKendall'),
            ('nonparametric.theil-sen-simple-regression', 'btm4_9TheilSen', 'TheilSenSimpleRegression', 'BeshTheilSen'),
            ('nonparametric.cochrans-q', 'btm4_5CochranQ', 'CochranSQTest', 'BeshCochranQ'),
            ('nonparametric.skillings-mack', 'btm4_6Skilling', 'SkillingsMackTest', 'BeshSkillingsMack'),
        ):
            row = next(r for r in active if r['analysisId'] == analysis)
            self.assertEqual((button, key, function), (row['windowsId'], row['catalogKey'], row['function']))
        repeated = next(r for r in active if r['analysisId']=='anova.oneway-repeated-measures')
        self.assertEqual(('OneWayRepeatedMeasuresANOVA','btm3_4OneWayRMANOVA','BeshRepeatedMeasures'),
                         (repeated['catalogKey'],repeated['windowsId'],repeated['function']))
        friedman = next(r for r in active if r['analysisId']=='nonparametric.friedman')
        self.assertEqual(('FriedmanTest','btm4_4Friedman','BeshFriedman'),
                         (friedman['catalogKey'],friedman['windowsId'],friedman['function']))
        passing_bablok = next(r for r in active if r['analysisId']=='agreement.passing-bablok')
        self.assertEqual(('PassingBablokRegression','btn10_1PassingBablok','BeshPassingBablok'),
                         (passing_bablok['catalogKey'],passing_bablok['windowsId'],passing_bablok['function']))
        icc = next(r for r in active if r['analysisId']=='agreement.icc')
        self.assertEqual(('IntraclassCorrelationCoefficients','btn10_6icc','BeshIcc'),
                         (icc['catalogKey'],icc['windowsId'],icc['function']))
    def test_checked_in_ledger_matches_actual_source_hashes(self):
        expected=json.loads((ribbon.ROOT/'docs/architecture/batch-04-07-ribbon-parity.json').read_text(encoding='utf-8'))
        self.assertEqual(ribbon.inventory(),expected)

if __name__=='__main__':unittest.main()
