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
if __name__=='__main__':unittest.main()
