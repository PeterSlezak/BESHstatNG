import csv,unittest,xml.etree.ElementTree as E
from fractions import Fraction as F
from pathlib import Path
ROOT=Path(__file__).resolve().parents[2];DOCS=ROOT/'BESHStatNG_Help_MkDocs/docs'
class MannWhitneyCochranHelpTests(unittest.TestCase):
    def test_rank_data_and_actual_portable_svg_preserve_pooled_categories(self):
        data=DOCS/'assets/data/mann-whitney59';rows=list(csv.DictReader((data/'long.csv').open()))
        self.assertEqual([1,2,2,5],[int(r['Value']) for r in rows if r['Group']=='G1'])
        svg=E.parse(DOCS/'assets/images/mann-whitney-rank59.svg').getroot();ns={'s':'http://www.w3.org/2000/svg'}
        rects=svg.findall('s:rect',ns);self.assertEqual(10,len(rects));self.assertEqual([1,3,5,6,7],[float(r.attrib['data-rank']) for r in rects[:5]])
        self.assertEqual([1,2,0,1,0],[int(r.attrib['data-count']) for r in rects[:5]])
    def test_gear_raw_long_wide_and_both_distinct_line_units(self):
        data=DOCS/'assets/data/cochran60';rows=list(csv.DictReader((data/'gear-wide.csv').open()));groups=[[F(r[key]) for r in rows] for key in rows[0]]
        def var(xs):
            mean=sum(xs)/len(xs);return sum((x-mean)**2 for x in xs)/(len(xs)-1)
        values=[var(g) for g in groups];overall=var(sum(groups,[]));self.assertEqual(F(529,1500000),sum(values))
        self.assertEqual(5,values.index(max(values)))
        long=list(csv.DictReader((data/'gear-long.csv').open()));self.assertEqual(100,len(long))
        for alpha,label in [(.05,'05'),(.01,'01')]:
            svg=E.parse(DOCS/f'assets/images/cochran-gear-{label}.svg').getroot();ns={'s':'http://www.w3.org/2000/svg'}
            points=svg.findall('s:circle',ns);self.assertEqual(10,len(points))
            for ref,point in zip(values,points):self.assertAlmostEqual(float(ref),float(point.attrib['data-variance']),delta=1e-14)
            lines=svg.findall('s:line',ns);self.assertEqual(2,len(lines));self.assertAlmostEqual(float(overall),float(lines[0].attrib['data-value']),delta=1e-14)
            self.assertNotEqual(lines[0].attrib['data-value'],lines[1].attrib['data-value'])
            self.assertEqual(str(alpha==.05).lower(),points[5].attrib['data-flagged'])
    def test_live_option_and_statistical_wording(self):
        mw=(DOCS/'methods/mann-whitney-test.md').read_text(encoding='utf-8');c=(DOCS/'methods/homogeneity-of-variance.md').read_text(encoding='utf-8')
        for word in ['Comparative pooled-rank histogram (vertical)','automatically','no histogram checkbox','within-group percentages','pooled midrank','200','NOT_RUN','no user Cancel button']:self.assertIn(word,mw)
        for word in ['equal-replication','conservative upper bound','Overall sample variance','Ccrit × sum','off by default','NOT_RUN','0.00003942464646464646']:self.assertIn(word,c)
        self.assertNotIn('Cochran bar chart',c)
    def test_data_initialization_scope_preserves_native_uncertainty_and_private_trace(self):
        for name in ['implementation-notes.md','methods/mann-whitney-test.md','methods/categorical-histogram.md']:
            text=(DOCS/name).read_text(encoding='utf-8')
            for word in ['Values before','XValues','Both series','zeros and half-integer midranks','inline Refresh','BESHSTAT_CATEGORICAL_TRACE=1','NOT_VERIFIED','MayRunNative=False','have not been read back','Valid readbacks with a blank chart']:
                self.assertIn(word,text)
            self.assertNotIn('QueueAsMacro',text)
        source=(ROOT/'BESHstatNG/src/Graphics/CategoricalHistogram.vb').read_text(encoding='utf-8')
        self.assertIn('native.Values=value.Clone()',source)
        self.assertIn('native.XValues=value.Clone()',source)
        self.assertNotIn('QueueAsMacro',source)
        self.assertNotIn('.ChartType = chartType',source)
if __name__=='__main__':unittest.main()
