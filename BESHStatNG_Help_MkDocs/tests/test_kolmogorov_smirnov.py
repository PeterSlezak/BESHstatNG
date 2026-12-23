import hashlib,re,unittest
import xml.etree.ElementTree as E
from pathlib import Path
ROOT=Path(__file__).resolve().parents[2]
DOCS=ROOT/'BESHStatNG_Help_MkDocs/docs'
class KsDocumentationTests(unittest.TestCase):
    def test_fixed_null_contract_and_separate_fitting(self):
        text=(DOCS/'methods/normality-tests.md').read_text(encoding='utf-8')
        for phrase in ['fully specified','N is sample size, not degrees of freedom','11/30','0.6871111111111111','p<=alpha','MayRunNative=False']:
            self.assertIn(phrase,text)
        self.assertIn('must not be passed',text)
    def test_canonical_bytes_and_five_generated_revisions(self):
        raw=(DOCS/'_meta/methods.yml').read_bytes()
        self.assertNotIn(b'\r',raw);self.assertFalse(raw.startswith(b'\xef\xbb\xbf'));self.assertTrue(raw.endswith(b'\n'))
        expected=hashlib.sha256(raw).hexdigest()
        paths={'BESHStat.Excel.Common/src/Analysis/GeneratedMethodMetadata.vb':2,'BESHstatNG/src/Help/HelpContext.vb':1,'BESHstatNG/src/Help/HelpLinks.vb':1,'BESHStatNG_Help_MkDocs/docs/assets/javascripts/help-routes.mjs':1}
        for path,count in paths.items():
            self.assertEqual([expected]*count,re.findall(r'\b[0-9a-f]{64}\b',(ROOT/path).read_text(encoding='utf-8-sig')),path)
    def test_fitted_mode_reproducibility_limits_and_uncertainty(self):
        text=(DOCS/'methods/normality-tests.md').read_text(encoding='utf-8')
        for phrase in ['off by default','unbiased sample SD','every','B=9999','B=1999','2731263','Wilson 95%','20,000,000','no Cancel button','p=(b+1)/(B+1)','SPSS/nortest']:
            self.assertIn(phrase,text)
        source=(ROOT/'BESHstatNG/src/UI/UibyID.KolmogorovSmirnovNormality.vb').read_text(encoding='utf-8')
        self.assertIn('AppGlobals.DefaultAlpha',source)
        self.assertNotIn('DoEvents',source)
        self.assertNotIn('WinFormsProgressReporter',source)
        designer=(ROOT/'BESHstatNG/src/UI/UibyID.Designer.vb').read_text(encoding='utf-8')
        self.assertIn('Me.ckKolmogorovSmirnov.Checked = False',designer)
        for name in ['cmbKsNullMode','txtKsMean','txtKsStandardDeviation','cmbKsReplicates']:
            self.assertIn('Friend WithEvents '+name,designer)
    def test_precomputed_chart_route_roles_and_portable_examples(self):
        page=(DOCS/'methods/normality-tests.md').read_text(encoding='utf-8')
        for phrase in ['20 statistic-available groups','50,000 points','prepares each requested KS drawing from the analyzed cohort','right-continuous','not native Excel screenshots','D− magnitude']:
            self.assertIn(phrase,page)
        host=(ROOT/'BESHstatNG/src/UI/UibyID.KolmogorovSmirnovNormality.vb').read_text(encoding='utf-8')
        self.assertIn('CumulativeDistributionPlotExcel.AddKsChart(sheet,plot,CDbl(anchor.Left),CDbl(anchor.Top))',
                      re.sub(r'\s*,\s*', ',', host))
        self.assertLess(host.index('NativeWorksheetDrawing.AtAnchor'), host.index('PublishWorksheetTables'))
        self.assertNotIn('AcquireWriter', host)
        renderer=(ROOT/'BESHstatNG/src/Graphics/CumulativeDistributionPlotExcel.vb').read_text(encoding='utf-8')
        self.assertIn('prepared.Kind = Global.BESHStatNG.Excel.Common.KolmogorovSmirnovPlotSeriesKind.DPlus',renderer)
        self.assertNotIn('KolmogorovSmirnov.Compute(',renderer)
        for name in ['fixed-uniform','fitted-normal']:
            svg=E.parse(DOCS/f'assets/images/kolmogorov-smirnov/{name}.svg').getroot()
            self.assertEqual('NOT_RUN',svg.attrib['data-native'])
            self.assertIn('KS', ''.join(svg.itertext()))
    def test_tied_continuous_reference_policy_and_synthetic_example(self):
        import csv
        text=(DOCS/'methods/normality-tests.md').read_text(encoding='utf-8')
        for phrase in ['unrounded continuous reference','coarse rounding','not guaranteed conservative','b=557, p=.0558','simulation error only','same-key tied and untied','all-equal']:
            self.assertIn(phrase,text)
        with (DOCS/'assets/data/kolmogorov-smirnov/synthetic-rounded36.csv').open(encoding='utf-8') as stream:
            values=[float(row[0]) for row in list(csv.reader(stream))[1:]]
        self.assertEqual(36,len(values));self.assertLess(len(set(values)),36)
        svg=E.parse(DOCS/'assets/images/kolmogorov-smirnov/synthetic-rounded36.svg').getroot()
        self.assertEqual('NOT_RUN',svg.attrib['data-native'])
        self.assertIn('p (approx.; ties)=0.0558',''.join(svg.itertext()))
        self.assertNotIn('but no continuous-null p or decision',text)
if __name__=='__main__':unittest.main()
