"""Bounded MCB data, inference wording and real producer/portable asset checks."""
import ast,csv,math,pathlib,unittest,xml.etree.ElementTree as E
ROOT=pathlib.Path(__file__).resolve().parents[2]
DOCS=ROOT/'BESHStatNG_Help_MkDocs/docs'
DATA=DOCS/'assets/data/015onewayanova/hsu-mcb'

class HsuMcbHelpTests(unittest.TestCase):
    def test_raw_downloads_and_reference_rows_cover_both_directions_and_alphas(self):
        for fixture,df,sse in [('balanced',8,8),('unequal',18,60.5)]:
            wide=list(csv.DictReader((DATA/f'{fixture}-wide.csv').open()))
            long=list(csv.DictReader((DATA/f'{fixture}-long.csv').open()))
            groups={g:[float(v[g]) for v in wide if v[g]] for g in 'ABCD'}
            self.assertEqual([(g,y) for g,ys in groups.items() for y in ys],[(v['Group'],float(v['Value'])) for v in long])
            means={g:math.fsum(ys)/len(ys) for g,ys in groups.items()}
            actual=math.fsum((y-means[g])**2 for g,ys in groups.items() for y in ys)
            self.assertEqual(sse,actual)
            cals=list(csv.DictReader((DATA/'r-calibrations.csv').open()))
            self.assertTrue(all(abs(float(c['df'])-df)<1e-12 and abs(float(c['mse'])-sse/df)<1e-12 for c in cals if c['fixture']==fixture))
            rows=[v for v in csv.DictReader((DATA/'r-rows.csv').open()) if v['fixture']==fixture]
            self.assertEqual(16,len(rows))
            self.assertEqual({.05,.01},{float(v['alpha']) for v in rows})
            self.assertEqual({-1,1},{int(v['direction']) for v in rows})
            for v in rows:
                i=int(v['id'][1:]);g='ABCD'[i];other=[means[h] for h in 'ABCD' if h!=g]
                target=means[g]-(max(other) if int(v['direction'])==1 else min(other))
                self.assertEqual(target,float(v['estimate']))
                self.assertLessEqual(float(v['lower']),0);self.assertGreaterEqual(float(v['upper']),0)
    def test_production_portable_assets_match_fixtures_and_affine_zero(self):
        ns={'s':'http://www.w3.org/2000/svg'}
        for name in ('high','low'):
            asset=DOCS/f'assets/images/015onewayanova/hsu-mcb-{name}.svg'
            fixture=ROOT/f'BESHStat.Excel.Common.Tests/TestData/HsuMcb58/worked-{name}.svg'
            self.assertEqual(asset.read_bytes(),fixture.read_bytes())
            svg=E.parse(asset).getroot();spec=E.parse(fixture.with_suffix('.xml')).getroot()
            self.assertIn('Portable illustration',''.join(svg.itertext()))
            a=spec.attrib;lo=float(a['min']);hi=float(a['max']);x=lambda value:90+(value-lo)/(hi-lo)*760
            zero=svg.find('.//s:line[@id="zero"]',ns)
            self.assertAlmostEqual(x(0),float(zero.attrib['x1']),places=10)
            plotted=[g for g in svg.findall('.//s:g',ns) if 'data-id' in g.attrib]
            self.assertEqual(4,len(plotted))
            for r,g in zip(spec.findall('row'),plotted):
                self.assertEqual(r.attrib['id'],g.attrib['data-id'])
                circle=g.find('s:circle',ns)
                self.assertAlmostEqual(x(float(r.attrib['estimate'])),float(circle.attrib['cx']),places=10)
                self.assertEqual(r.attrib['retained'],g.attrib['data-retained'])
    def test_live_help_states_constrained_semantics_automatic_chart_and_limits(self):
        text=(DOCS/'methods/one-way-anova.md').read_text(encoding='utf-8-sig');compact=' '.join(text.replace('**','').split())
        for term in ('constrained','one-sided','Highest mean is best','Lowest mean is best','best of other means','Every constrained interval contains zero','designated true best','no separate plot checkbox','240 UTF-16','6000','24-point','standard editable chart is a Windows option','SimultaneousBoundPlot','count ratios through 1:10,000'):
            self.assertIn(term,compact)
        for page in ('data-selection.md','implementation-notes.md','whats-new.md'):
            self.assertIn('Hsu MCB',(DOCS/page).read_text(encoding='utf-8-sig'))
        ast.parse((DATA/'reference.py').read_text(encoding='utf-8-sig'))
    def test_actual_designer_worker_and_shared_standard_chart_are_wired(self):
        ui=(ROOT/'BESHstatNG/src/UI/UibyID.vb').read_text(encoding='utf-8-sig')
        designer=(ROOT/'BESHstatNG/src/UI/UibyID.Designer.vb').read_text(encoding='utf-8-sig')
        for name,kind in [('ckHsuMcb','CheckBox'),('cmbHsuMcbBest','ComboBox')]:
            self.assertEqual(1,designer.count(f'Me.{name} = New System.Windows.Forms.{kind}()'))
            self.assertIn(f'Friend WithEvents {name} As Windows.Forms.{kind}',designer)
            self.assertNotIn(f'New System.Windows.Forms.{kind}',ui.split('Private Const BoxPlotLegacyPaletteIndex')[0])
        self.assertEqual(1,ui.count('Handles ckHsuMcb.CheckedChanged'))
        self.assertIn('hsuMcb:=CreateHsuMcbGuiOptions()',ui)
        self.assertIn('options.Dunnett IsNot Nothing OrElse options.HsuMcb IsNot Nothing',ui)
        self.assertIn('simultaneousBoundPlot:=True',ui)
        self.assertIn('AddHsuMcbData(sheet, mcbChart',ui)
        self.assertIn('RunSharedOutput(analysisResult, res, alpha, drawings',ui)
        self.assertNotIn('New HsuMcbExcelSurface',ui)
        self.assertNotIn('ckHsuMcbPlot',ui+designer)

if __name__=='__main__':unittest.main()
