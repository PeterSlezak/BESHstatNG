"""Bounded Dunnett Help, executable-data and production-SVG contracts."""
import csv,math,pathlib,unittest,xml.etree.ElementTree as ET
ROOT=pathlib.Path(__file__).resolve().parents[2]
HELP=ROOT/'BESHStatNG_Help_MkDocs'
DATA=HELP/'docs/assets/data/015onewayanova'

class DunnettHelpTests(unittest.TestCase):
    def test_downloads_reproduce_admitted_family_and_independent_summaries(self):
        with (DATA/'dunnett-wide.csv').open() as f:wide=list(csv.DictReader(f))
        with (DATA/'dunnett-long.csv').open() as f:long=list(csv.DictReader(f))
        groups={name:[float(row[name]) for row in wide if row[name]] for name in ('A','C','B','D')}
        self.assertEqual({'A':4,'C':5,'B':6,'D':7},{k:len(v) for k,v in groups.items()})
        self.assertEqual([(k,y) for k,values in groups.items() for y in values],[(r['Group'],float(r['Value'])) for r in long])
        means={k:math.fsum(v)/len(v) for k,v in groups.items()}
        sse=math.fsum((v-means[k])**2 for k,values in groups.items() for v in values)
        self.assertEqual(60.5,sse)
        with (DATA/'dunnett-reference.csv').open() as f:refs=list(csv.DictReader(f))
        self.assertEqual(6,len(refs))
        for r in refs:
            self.assertEqual(18,float(r['df']))
            self.assertAlmostEqual(sse/18,float(r['mse']),places=12)
            self.assertEqual(means[r['treatment']]-means['C'],float(r['estimate']))
            se=math.sqrt(sse/18*(1/len(groups[r['treatment']])+1/5))
            self.assertAlmostEqual(se,float(r['se']),places=12)
    def test_portable_svg_is_identical_to_production_geometry_fixture(self):
        asset=HELP/'docs/assets/images/015onewayanova/dunnett-simultaneous-ci.svg'
        fixture=ROOT/'BESHStat.Excel.Common.Tests/TestData/Dunnett55/worked-unequal.svg'
        self.assertEqual(asset.read_bytes(),fixture.read_bytes())
        svg=ET.parse(asset).getroot();self.assertIn('Portable rendering',''.join(svg.itertext()))
        capture=ET.parse(fixture.with_suffix('.xml')).getroot();a=capture.attrib
        self.assertEqual('0.05',a['alpha'])
        primitives={p.attrib['id']:p.attrib for p in capture.findall('primitive')}
        def x(value):return float(a['plotLeft'])+(value-float(a['minimum']))/(float(a['maximum'])-float(a['minimum']))*float(a['plotWidth'])
        self.assertAlmostEqual(x(0),float(primitives['zero']['x']),places=9)
        ns={'s':'http://www.w3.org/2000/svg'}
        labels={e.attrib['id']:e.find('s:text',ns) for e in svg.findall('s:g',ns)}
        for id,p in primitives.items():
            if p['kind']!='text':continue
            centered=p['role'] in ('tick','zero-label','axis-label')
            self.assertEqual('middle' if centered else 'start',labels[id].attrib['text-anchor'])
            self.assertAlmostEqual(float(p['x'])+(float(p['x2'])/2 if centered else 0),float(labels[id].attrib['x']),places=9)
        for row in capture.findall('row'):
            id=row.attrib['id'];self.assertAlmostEqual(x(float(row.attrib['lower'])),float(primitives['interval:'+id]['x']),places=9)
            self.assertAlmostEqual(x(float(row.attrib['upper'])),float(primitives['interval:'+id]['x2']),places=9)
    def test_actual_help_describes_selection_inference_plot_and_unrun_native_scope(self):
        text=(HELP/'docs/methods/one-way-anova.md').read_text(encoding='utf-8-sig')
        compact=' '.join(text.replace('**','').split())
        for term in ('two-sided single-step','treatment minus control','common positive variance','Load control','starts unchecked','zero difference','Non-rejection','Select the data','6000','240','dunnett-wide.csv','dunnett-reference.py'):
            self.assertIn(term,compact)
        for page in ('data-selection.md','implementation-notes.md','whats-new.md'):
            self.assertIn('Dunnett',(HELP/'docs'/page).read_text(encoding='utf-8-sig'))
        for file in ('dunnett-reference.py','dunnett-reference.R','dunnett-prespecified.json'):
            self.assertTrue((DATA/file).is_file())
        for term in ('no separate plot option','does not require an output destination','automatically','retry','For software integrations'):
            self.assertIn(term,compact)
        for term in ('plot (both initially off)','plot** is optional and starts unchecked','dependent request'):
            self.assertNotIn(term,text)
    def test_designer_event_and_run_use_the_managed_policy_without_dynamic_controls(self):
        ui=(ROOT/'BESHstatNG/src/UI/UibyID.vb').read_text(encoding='utf-8-sig')
        designer=(ROOT/'BESHstatNG/src/UI/UibyID.Designer.vb').read_text(encoding='utf-8-sig')
        for name,kind in [('ckDunnett','CheckBox'),('cmbDunnettControl','ComboBox'),('btDunnettChoices','Button')]:
            self.assertEqual(1,designer.count(f'Me.{name} = New System.Windows.Forms.{kind}()'))
            self.assertIn(f'Friend WithEvents {name} As Windows.Forms.{kind}',designer)
            self.assertNotIn(f'New System.Windows.Forms.{kind}',ui.split('Private Const BoxPlotLegacyPaletteIndex')[0])
        for obsolete in ('ckDunnett54','cmbDunnettControl54','btDunnettChoices54','ckDunnettPlot55','UpdateDunnettPlotState55'):
            self.assertNotIn(obsolete,ui+designer)
        self.assertEqual(1,ui.count('Handles btDunnettChoices.Click'))
        self.assertEqual(1,ui.count('Handles ckDunnett.CheckedChanged'))
        self.assertNotIn('AddHandler btDunnettChoices.Click',ui)
        self.assertIn('dunnett:=CreateDunnettGuiOptions()',ui)
        self.assertIn('New DunnettOptions(control, simultaneousCiPlot:=True)',ui)
        self.assertIn('checkInputs(includeOutput:=False, referenceCheck:=DunnettInputReferenceCheck)',ui)
        self.assertIn('ValidateDunnettGuiRequest(options.Dunnett, captured, alpha)',ui)
        self.assertIn('AddDunnettData(sheet, dunnettChart',ui)
        self.assertIn('RunSharedOutput(analysisResult, res, alpha, drawings',ui)
        self.assertNotIn('New DunnettExcelSurface',ui)
    def test_whole_column_tutorial_and_standard_windows_mcp_policy(self):
        text=(HELP/'docs/methods/one-way-anova.md').read_text(encoding='utf-8-sig')
        for term in ('whole-column','10,000','worksheet row','standard Excel MCP','dark blue circular','306238/45','Untreated'):
            self.assertIn(term,text)
        with (DATA/'whole-column-long.csv').open() as f: rows=list(csv.DictReader(f))
        groups={}
        for row in rows:groups.setdefault(row['Group'],[]).append(float(row['Value']))
        self.assertEqual([6,6,6],[len(v) for v in groups.values()])
        means=[math.fsum(v)/len(v) for v in groups.values()]
        self.assertEqual([212/3,84,-55],means)
        self.assertAlmostEqual(306238/3,math.fsum((x-m)**2 for v,m in zip(groups.values(),means) for x in v),places=9)

if __name__=='__main__':unittest.main()
