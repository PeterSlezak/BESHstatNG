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
        result = ribbon.inventory()
        self.assertEqual(dict(buttons=90, methodOccurrences=85, methods=82, categories=13, utilities=5,
                              officeOnlyMethods=4), result['summary'])
        ancova, = [row for row in result['occurrences'] if row['analysisId'] == 'anova.ancova']
        self.assertEqual(('Ancova', 'btm3_6Ancova', 'BeshAncova'),
                         (ancova['catalogKey'], ancova['windowsId'], ancova['function']))
        nca, = [row for row in result['occurrences'] if row['analysisId'] == 'pk-nca']
        self.assertEqual(('PkNca', 'btmPK_Nca', 'BeshPkNca', 'PK/PD', True),
                         (nca['catalogKey'], nca['windowsId'], nca['function'], nca['category'], nca['available']))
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
    def test_compact_manifest_buttons_locales_and_distinct_icons(self):
        manifest=ET.parse(ribbon.ROOT/'BESHStat.OfficeAddin/manifest-dev.xml')
        ns={'ov':'http://schemas.microsoft.com/office/taskpaneappversionoverrides',
            'bt':'http://schemas.microsoft.com/office/officeappbasictypes/1.0',
            'xsi':'http://www.w3.org/2001/XMLSchema-instance'}
        tab,=manifest.findall('.//ov:CustomTab',ns)
        group,=tab.findall('ov:Group',ns)
        controls=group.findall('ov:Control',ns)
        self.assertEqual(ribbon.inventory()['currentOfficeSurface']['controlIds'],[c.get('id') for c in controls])
        self.assertEqual(['Button']*6,[c.get('{'+ns['xsi']+'}type') for c in controls])
        self.assertFalse(manifest.findall('.//ov:Enabled',ns))
        strings={s.get('id'):s for s in manifest.findall('.//bt:String',ns)}
        images={s.get('id'):s.get('DefaultValue') for s in manifest.findall('.//bt:Images/bt:Image',ns)}
        self.assertEqual(18,len(set(images.values())))
        for element in [tab,group,*controls]:
            label=strings[element.find('ov:Label',ns).get('resid')]
            self.assertTrue(label.get('DefaultValue'))
            localized=label.find('bt:Override[@Locale="sk-SK"]',ns)
            self.assertTrue(localized.get('Value'))
        self.assertEqual('Taskpane.Url',controls[0].find('ov:Action/ov:SourceLocation',ns).get('resid'))
        self.assertEqual(['BeshAncova','BeshAbout','BeshHelp','BeshSettings','BeshLog'],
                         [c.find('ov:Action/ov:FunctionName',ns).text for c in controls[1:]])
        for image in manifest.findall('.//ov:Icon/bt:Image',ns):
            size=int(image.get('size'))
            url=images[image.get('resid')]
            self.assertTrue(url.startswith('https://localhost:7141/icons/'))
            raw=(ribbon.ROOT/'BESHStat.OfficeAddin/wwwroot/icons'/url.rsplit('/',1)[1]).read_bytes()
            self.assertEqual(b'\x89PNG\r\n\x1a\n',raw[:8])
            self.assertEqual((size,size),struct.unpack('>II',raw[16:24]))
            self.assertTrue(raw.endswith(b'IEND\xaeB`\x82'))

    def test_legacy_actions_retain_verified_method_and_utility_routes(self):
        rows=ribbon.inventory()['occurrences'];active=[r for r in rows if r['available']]
        self.assertEqual(57, len(active))
        self.assertEqual({
            ('About', 'btn00_1About', 'BeshAbout', True), ('Help', 'btn00_2Help', 'BeshHelp', True),
            ('Settings', 'btn00_3Settings', 'BeshSettings', True), ('ShowLog', 'btn00_4logShow', 'BeshLog', True),
            ('ExportChart', 'btn00_5ExportChart', 'BeshUnavailable', False)},
            {(r['catalogKey'], r['windowsId'], r['function'], r['available']) for r in rows if r['kind'] == 'utility'})
        self.assertEqual({'pk-nca','anova.oneway','anova.ancova','nonparametric.kruskal-wallis','descriptive.statistics','assumptions.normality-tests',
                          'assumptions.univariate-outliers','assumptions.homogeneity-of-variance','assumptions.symmetry','parametric.paired-t-test',
                          'nonparametric.wilcoxon-signed-rank','nonparametric.spearman-rank-correlation',
                          'nonparametric.kendall-rank-correlation','nonparametric.theil-sen-simple-regression',
                          'anova.oneway-repeated-measures','nonparametric.friedman','nonparametric.cochrans-q','nonparametric.skillings-mack',
                          'contingency.two-by-two','contingency.proportions','contingency.rxc','contingency.mantel-haenszel','agreement.passing-bablok','agreement.icc','agreement.deming','agreement.bland-altman',
                          'sample-size.log-rank','sample-size.cox-regression','sample-size.icc','sample-size.bland-altman',
                          'sample-size.independent-proportions','sample-size.paired-t-test','sample-size.single-proportion','sample-size.unpaired-t-test',
                          'regression.linear-model','regression.gee','regression.multinomial-logit','regression.ordinal-logit',
                          'regression.poisson-log','regression.gaussian-identity','regression.negative-binomial-2',
                          'regression.binomial-glm','regression.gamma-glm','regression.zero-inflated-poisson',
                          'survival.kaplan-meier','survival.logrank','survival.cox-ph','survival.aalen-johansen','survival.fine-gray',
                          'regression.mmrm','regression.lmm'},
                         {r['analysisId'] for r in active if r['kind']=='method'})
        paired = next(r for r in active if r['analysisId']=='parametric.paired-t-test')
        self.assertEqual(('PairedSingleSampleTTests','btm3_1PairedT','BeshPairedTTest'),
                         (paired['catalogKey'],paired['windowsId'],paired['function']))
        spearman = next(r for r in active if r['analysisId']=='nonparametric.spearman-rank-correlation')
        self.assertEqual(('SpearmanRankCorrelation','btm4_7Spearman','BeshSpearman'),
                         (spearman['catalogKey'],spearman['windowsId'],spearman['function']))
        for analysis, button, key, function in (
            ('anova.ancova', 'btm3_6Ancova', 'Ancova', 'BeshAncova'),
            ('survival.logrank', 'btm6_2Logrank', 'LogrankTest', 'BeshSurvivalLogRank'),
            ('survival.aalen-johansen', 'btm6_4AalenJohansen', 'AalenJohansen', 'BeshAalenJohansen'),
            ('survival.fine-gray', 'btm6_5FineGray', 'FineGray', 'BeshFineGray'),
            ('regression.mmrm', 'btm7_9MMRM', 'MixedModelsForRepeatedMeasuresMMRM', 'BeshMmrm'),
            ('regression.lmm', 'btm7_10LMM', 'LinearMixedModelsLMM', 'BeshLmm'),
            ('nonparametric.kendall-rank-correlation', 'btm4_8Kendall', 'KendallSRankCorrelation', 'BeshKendall'),
            ('nonparametric.theil-sen-simple-regression', 'btm4_9TheilSen', 'TheilSenSimpleRegression', 'BeshTheilSen'),
            ('nonparametric.cochrans-q', 'btm4_5CochranQ', 'CochranSQTest', 'BeshCochranQ'),
            ('nonparametric.skillings-mack', 'btm4_6Skilling', 'SkillingsMackTest', 'BeshSkillingsMack'),
        ):
            row = next(r for r in active if r['analysisId'] == analysis)
            self.assertEqual((button, key, function), (row['windowsId'], row['catalogKey'], row['function']))
        for analysis, key, function, buttons in (
            ('survival.kaplan-meier', 'KaplanMeierPlot', 'BeshKaplanMeier', {'btm2_4KM', 'btm6_1KM'}),
            ('survival.cox-ph', 'CoxRegression', 'BeshCoxPh', {'btm6_3Cox', 'btm7_5Cox'}),
        ):
            self.assertEqual({(button, key, function) for button in buttons},
                {(r['windowsId'], r['catalogKey'], r['function']) for r in active if r['analysisId'] == analysis})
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
