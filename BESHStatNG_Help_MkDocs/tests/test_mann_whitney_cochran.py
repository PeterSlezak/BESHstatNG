import csv,re,unittest,xml.etree.ElementTree as E
from fractions import Fraction as F
from pathlib import Path
ROOT=Path(__file__).resolve().parents[2];DOCS=ROOT/'BESHStatNG_Help_MkDocs/docs'
class MannWhitneyCochranHelpTests(unittest.TestCase):
    def test_ordinary_fd_examples_and_production_route(self):
        rows=list(csv.DictReader((DOCS/'assets/data/mann-whitney59/long.csv').open()))
        self.assertEqual([1,2,2,5],[int(row['Value']) for row in rows if row['Group']=='G1'])
        self.assertEqual([2,4,6],[int(row['Value']) for row in rows if row['Group']=='G2'])
        self.assertFalse((DOCS/'assets/images/mann-whitney-rank59.svg').exists())
        source=(ROOT/'BESHstatNG/src/DM/WindowsMannWhitneyChart.vb').read_text(encoding='utf-8')
        self.assertIn('MannWhitneyApplicationService.PrepareCompatibilityInput',source)
        self.assertNotIn('CategoricalHistogramCore.Compute',source)
        shared=(ROOT/'BESHStat.Excel.Common/src/Analysis/MannWhitneyPreparation.vb').read_text(encoding='utf-8')
        self.assertEqual(1,shared.count('CategoricalHistogramCore.Compute('))
        self.assertIn('CategoricalHistogramBinningRule.FreedmanDiaconis',shared)
        self.assertNotIn('RankHistogram',source)
        renderer=(ROOT/'BESHstatNG/src/Graphics/CategoricalHistogram.vb').read_text(encoding='utf-8')
        self.assertIn('seriesCollection As SeriesCollection',renderer)
        for retired in ['AddRankChart','ICategoricalHistogram','NativeBindingTrace','QueueAsMacro','Friend Shared Function Render']:
            self.assertNotIn(retired,renderer)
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
        for word in ['Comparative histogram vertical','automatically','no histogram checkbox','within-group percentages','original admitted measurements','Freedman–Diaconis','Chart availability','no user Cancel button']:self.assertIn(word,mw)
        for word in ['equal-replication','conservative upper bound','Overall sample variance','Ccrit × sum','off by default','A plotting warning','0.00003942464646464646']:self.assertIn(word,c)
        self.assertNotIn('Cochran bar chart',c)
    def test_scope_does_not_claim_native_success_or_reopen_renderer(self):
        text=(DOCS/'methods/mann-whitney-test.md').read_text(encoding='utf-8')
        for word in ['Chart availability','zero interquartile range','not pooled ranks']:
            self.assertIn(word,text)
        self.assertNotIn('mann-whitney-rank59.svg',text)
        self.assertNotIn('BESHSTAT_CATEGORICAL_TRACE',text)
    def test_worksheet_route_plans_tables_and_drawings_before_publication(self):
        ui=(ROOT/'BESHstatNG/src/UI/UibyID.vb').read_text(encoding='utf-8')
        run=re.search(r'(?ms)^    Private Sub RunMannWhitney\(data As MultiGroupsUnpairedData\).*?^    End Sub',ui).group(0)
        render=re.search(r'(?ms)^    Private Shared Function PrepareMannWhitneyHistogram\(.+?^    End Function',ui).group(0)
        workflow=(ROOT/'BESHstatNG/src/DM/WindowsCompetingRiskWorkflow.vb').read_text(encoding='utf-8')
        publish=run.index('PublishPreparedReport')
        dispatch=re.search(r'(?ms)^    Private Sub PublishPreparedReport\(.+?^    End Sub',ui).group(0)
        self.assertIn('fittedWorksheetReport.Complete(document',dispatch)
        self.assertIn('StatisticalOutputSession.PublishWorksheetReport',dispatch)
        self.assertLess(run.index('New NativeWorksheetDrawing("Box plot"'),publish)
        self.assertLess(run.index('MannWhitneyHistogramDrawing(prepared.Histogram)'),publish)
        self.assertLess(run.index('Dim document As New OutputDocument'),publish)
        descriptor=re.search(r'(?ms)^    Friend Shared Function MannWhitneyHistogramDrawing\(.+?^    End Function',ui).group(0)
        self.assertIn('prepareBeforeTables:=bind',descriptor)
        self.assertIn('beforeTables:=prepareDrawing',workflow)
        self.assertEqual(1,render.count('CategoricalHistogramExcel.AddOwnedChart('))
        self.assertIn('shape.Chart.Refresh()',render)
        self.assertIn('CDbl(area.Left), CDbl(area.Top)',render)
        for eager in ['GetResultWriter', 'ExecuteMannWhitneyChartFirst', '.ChartObjects']:
            self.assertNotIn(eager,run)
        doc=(DOCS/'methods/mann-whitney-test.md').read_text(encoding='utf-8')
        for word in ['The chart opens with the two groups plotted on opposite sides of zero.','before creating a destination','bin preparation unavailable']:
            self.assertIn(word,doc)
if __name__=='__main__':unittest.main()
