import hashlib,re,unittest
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
        self.assertNotIn(b'\r',raw);self.assertFalse(raw.startswith(b'\xef\xbb\xbf'));self.assertFalse(raw.endswith(b'\n'))
        expected=hashlib.sha256(raw).hexdigest()
        paths={'BESHStat.Excel.Common/src/Analysis/GeneratedMethodMetadata.vb':2,'BESHstatNG/src/Help/HelpContext.vb':1,'BESHstatNG/src/Help/HelpLinks.vb':1,'BESHStatNG_Help_MkDocs/docs/assets/javascripts/help-routes.mjs':1}
        for path,count in paths.items():
            self.assertEqual([expected]*count,re.findall(r'\b[0-9a-f]{64}\b',(ROOT/path).read_text(encoding='utf-8-sig')),path)
    def test_fitted_mode_reproducibility_limits_and_uncertainty(self):
        text=(DOCS/'methods/normality-tests.md').read_text(encoding='utf-8')
        for phrase in ['off by default','unbiased sample SD','every','B=9999','B=1999','2731263','Wilson 95%','20,000,000','no Cancel button','p=(b+1)/(B+1)','SPSS/nortest']:
            self.assertIn(phrase,text)
        source=(ROOT/'BESHstatNG/src/UI/UibyID.Ks63.vb').read_text(encoding='utf-8')
        self.assertIn('AppGlobals.DefaultAlpha',source)
        self.assertNotIn('DoEvents',source)
        self.assertNotIn('WinFormsProgressReporter',source)
        designer=(ROOT/'BESHstatNG/src/UI/UibyID.Designer.vb').read_text(encoding='utf-8')
        self.assertIn('Me.ckKolmogorovSmirnov.Checked = False',designer)
        for name in ['cmbKsNullMode','txtKsMean','txtKsStandardDeviation','cmbKsReplicates']:
            self.assertIn('Friend WithEvents '+name,designer)
if __name__=='__main__':unittest.main()
