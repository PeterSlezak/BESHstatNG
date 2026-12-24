from pathlib import Path
import hashlib,re,csv,unittest
ROOT=Path(__file__).resolve().parents[2]
DOCS=ROOT/'BESHStatNG_Help_MkDocs/docs'

class GraphicalEnhancementDocumentationTests(unittest.TestCase):
    def test_grubbs_correction_and_honest_plot_description(self):
        text=(DOCS/'methods/univariate-outliers.md').read_text(encoding='utf-8')
        for phrase in ['uses every included observation','G>Gcrit','BESH.ASM.GRUBBS','1.785094858736063','1.715037312343364','not confidence intervals','admitted observation ordinal','no new checkbox','no unique physical row','If only a chart fails']:
            self.assertIn(phrase,text)
        values=list(csv.reader((DOCS/'assets/data/outlier-plots/grubbs-wide.csv').open(encoding='utf-8')))
        self.assertEqual(6,len(values));self.assertEqual('50',values[1][1])
        udf=(DOCS/'udf/assumptions.md').read_text(encoding='utf-8')
        self.assertIn('including the first',udf)
    def test_ratio_raw_log_intervals_orientation_and_qualified_history(self):
        text=(DOCS/'methods/2x2-table.md').read_text(encoding='utf-8')
        for phrase in ['Conditional mid-p (Cornfield)', 'column-based', '(a/(a+c))/(b/(b+d))', 'raw positive', 'null=1', 'same owned charts', 'no graphical row', 'No epsilon', 'not an independent coverage validation', 'Select the Windows analysis for editable ratio charts']:
            self.assertIn(phrase,text)
        self.assertIn('historical',text.lower())
        self.assertEqual('12,8\n6,14\n',(DOCS/'assets/data/contingency-forest/positive-two-by-two.csv').read_text())
    def test_ordinal_stored_untruncated_intervals_and_orientation(self):
        text=(DOCS/'methods/rxc-table.md').read_text(encoding='utf-8')
        for phrase in ['four separate', 'association coefficient', 'null=0', 'columns-as-dependent', 'full untruncated interval', '0.#########', 'not possible parameter values', 'zero SE', 'constant row or column', 'same owned charts', 'Use Excel for Windows for editable ordinal-association charts']:
            self.assertIn(phrase.casefold(),' '.join(text.split()).casefold())
        self.assertEqual('12,4,1,0\n3,10,4,1\n0,2,8,14\n',(DOCS/'assets/data/ordinal-association/ordered-three-by-four.csv').read_text())
    def test_canonical_catalog_bytes_and_five_generated_hashes(self):
        data=(DOCS/'_meta/methods.yml').read_bytes()
        self.assertFalse(data.startswith(b'\xef\xbb\xbf'));self.assertNotIn(b'\r',data);self.assertTrue(data.endswith(b'\n'))
        digest=hashlib.sha256(data).hexdigest()
        for path,count in {'BESHStat.Excel.Common/src/Analysis/GeneratedMethodMetadata.vb':2,'BESHstatNG/src/Help/HelpContext.vb':1,'BESHstatNG/src/Help/HelpLinks.vb':1,'BESHStatNG_Help_MkDocs/docs/assets/javascripts/help-routes.mjs':1}.items():
            self.assertEqual([digest]*count,re.findall(r'\b[0-9a-f]{64}\b',(ROOT/path).read_text(encoding='utf-8-sig')))

if __name__=='__main__':unittest.main()
