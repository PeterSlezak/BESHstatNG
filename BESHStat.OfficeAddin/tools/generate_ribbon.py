"""Reconcile actual Windows Ribbon and authored catalog; generate Office projections.
No Windows callback is executable here. Run with --check in verification tests.
"""
import argparse
import hashlib
import json
from pathlib import Path
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape
import yaml

ROOT = Path(__file__).resolve().parents[2]
RIBBON = ROOT / 'BESHstatNG/Resources/RibbonXML.xml'
CATALOG = ROOT / 'BESHStatNG_Help_MkDocs/docs/_meta/methods.yml'
SUPPORTED = {'pk-nca': 'BeshPkNca', 'anova.oneway': 'BeshAnova', 'anova.ancova': 'BeshAncova', 'nonparametric.kruskal-wallis': 'BeshKruskal', 'descriptive.statistics': 'BeshDescriptive',
             'assumptions.normality-tests': 'BeshNormality', 'assumptions.univariate-outliers': 'BeshOutliers',
             'assumptions.homogeneity-of-variance': 'BeshHomogeneity', 'assumptions.symmetry': 'BeshSymmetry',
             'parametric.paired-t-test': 'BeshPairedTTest',
             'nonparametric.spearman-rank-correlation': 'BeshSpearman',
             'nonparametric.kendall-rank-correlation': 'BeshKendall',
             'nonparametric.theil-sen-simple-regression': 'BeshTheilSen',
             'nonparametric.cochrans-q': 'BeshCochranQ',
             'nonparametric.skillings-mack': 'BeshSkillingsMack',
             'regression.linear-model': 'BeshLinearModel',
             'regression.gee': 'BeshGee',
             'regression.multinomial-logit': 'BeshMultinomial', 'regression.ordinal-logit': 'BeshOrdinal',
             'regression.poisson-log': 'BeshPoissonLog',
             'regression.gaussian-identity': 'BeshGaussianIdentity',
             'regression.negative-binomial-2': 'BeshNegativeBinomial2',
             'regression.binomial-glm': 'BeshBinomialGlm',
             'regression.gamma-glm': 'BeshGammaGlm',
             'regression.zero-inflated-poisson': 'BeshZeroInflatedPoisson',
             'survival.kaplan-meier': 'BeshKaplanMeier', 'survival.logrank': 'BeshSurvivalLogRank',
             'survival.cox-ph': 'BeshCoxPh',
             'survival.aalen-johansen': 'BeshAalenJohansen',
             'survival.fine-gray': 'BeshFineGray',
             'regression.mmrm': 'BeshMmrm',
             'regression.lmm': 'BeshLmm',
             'nonparametric.wilcoxon-signed-rank': 'BeshWilcoxon',
             'anova.oneway-repeated-measures': 'BeshRepeatedMeasures',
             'nonparametric.friedman': 'BeshFriedman',
             'contingency.two-by-two': 'BeshTwoByTwo', 'contingency.proportions': 'BeshProportions',
             'contingency.rxc': 'BeshRxC', 'contingency.mantel-haenszel': 'BeshMantelHaenszel',
             'agreement.passing-bablok': 'BeshPassingBablok', 'agreement.icc': 'BeshIcc',
             'agreement.deming': 'BeshDeming', 'agreement.bland-altman': 'BeshBlandAltman',
             'sample-size.paired-t-test': 'BeshSampleSizePairedTTest',
             'sample-size.unpaired-t-test': 'BeshSampleSizeUnpairedTTest',
             'sample-size.single-proportion': 'BeshSampleSizeSingleProportion',
             'sample-size.independent-proportions': 'BeshSampleSizeIndependentProportions',
             'sample-size.log-rank': 'BeshSampleSizeLogRank',
             'sample-size.cox-regression': 'BeshSampleSizeCox',
             'sample-size.icc': 'BeshSampleSizeIcc',
             'sample-size.bland-altman': 'BeshSampleSizeBlandAltman',}
UTILITIES = {'About': ('about', 'BeshAbout'), 'Help': ('help', 'BeshHelp'), 'Settings': ('options', 'BeshSettings'),
             'ShowLog': ('diagnostics', 'BeshLog'), 'ExportChart': ('export', 'BeshUnavailable')}
UTILITY_RESOURCES = {
    'About': ('O doplnku', 'Show version, license, and platform.', 'Zobrazí verziu, licenciu a platformu.'),
    'Help': ('Pomoc', 'Open BESHStatNG Help.', 'Otvorí pomocníka BESHStatNG.'),
    'Settings': ('Nastavenia', 'Edit analysis and language defaults.', 'Upraví predvolené možnosti analýzy a jazyka.'),
    'ShowLog': ('Zobraziť denník', 'View the session diagnostics.', 'Zobrazí diagnostiku relácie.'),
}

def inventory(ribbon=RIBBON, catalog=CATALOG):
    data = yaml.safe_load(catalog.read_text(encoding='utf-8'))
    methods = data['methods']; commands = data['commands']
    mapped = {}
    for kind, items in [('method', methods), ('utility', commands)]:
        for m in items:
            for rid in m.get('ribbonIds', [m.get('ribbonId')]):
                if rid is None: continue
                if rid in mapped: raise ValueError('Duplicate authored Ribbon ID: ' + rid)
                mapped[rid] = (kind, m)
    ns = {'r': 'http://schemas.microsoft.com/office/2009/07/customui'}
    tree = ET.parse(ribbon); parent = {child: node for node in tree.iter() for child in node}
    rows = []; seen = set(); categories = []
    for button in tree.findall('.//r:button', ns):
        rid = button.attrib['id']
        if rid in seen: raise ValueError('Duplicate physical Ribbon ID: '+rid)
        seen.add(rid)
        if rid not in mapped: raise ValueError('Unmapped Windows Ribbon ID: '+rid)
        kind, m = mapped[rid]; category = parent[button].get('label', 'Utilities') if kind == 'method' else 'Utilities'
        if kind == 'method' and category not in categories: categories.append(category)
        callbacks = m.get('onActions', [m.get('onAction')])
        if button.attrib['onAction'] not in callbacks: raise ValueError('Callback mismatch: '+rid)
        analysis = m.get('analysisId'); available = analysis in SUPPORTED if kind == 'method' else m['key'] != 'ExportChart'
        destination, function = ('analysis', SUPPORTED.get(analysis, 'BeshUnavailable')) if kind == 'method' else UTILITIES[m['key']]
        rows.append(dict(windowsId=rid, category=category, caption=button.attrib['label'], callback=button.attrib['onAction'],
            catalogKey=m['key'], analysisId=analysis, kind=kind, commandId=('method.'+m['key'] if kind == 'method' else destination),
            manifestId='Besh.'+rid, officeGroup='Besh.Analysis'+str((categories.index(category)//4)+1) if kind == 'method' else 'Besh.Workspace',
            function=function, destination=destination, available=available,
            capability='registered-editor/ExcelApi1.17' if kind == 'method' and available else 'utility' if available else 'not-implemented',
            disposition='editor-only; explicit Run/Write' if kind == 'method' and available else 'working utility' if available else 'disabled; no execution'))
    if set(mapped) != seen: raise ValueError('Authored Ribbon IDs absent in XML: '+str(sorted(set(mapped)-seen)))
    missing = {m['key'] for m in methods} - {r['catalogKey'] for r in rows if r['kind']=='method'}
    if missing: raise ValueError('Catalog methods without Ribbon mapping: '+str(sorted(missing)))
    for m in data.get('officeMethods', []):
        category, analysis = m['categories'][0], m['analysisId']
        if category not in categories or analysis not in SUPPORTED:
            raise ValueError('Office workflow lacks an implemented Ribbon action: '+analysis)
        rows.append(dict(windowsId='', category=category, caption=m['title'], callback='', catalogKey=m['key'],
            analysisId=analysis, kind='method', commandId='method.'+m['key'], manifestId='Besh.Office.'+m['key'],
            officeGroup='Besh.Analysis'+str((categories.index(category)//4)+1), function=SUPPORTED[analysis],
            destination='analysis', available=True, capability='registered-editor/ExcelApi1.17',
            disposition='Office-only editor; explicit Run/Write'))
    tab = tree.find('.//r:tab', ns)
    group = tab.find('r:group', ns)
    launcher = group.find("r:menu[@id='MainMenu']", ns)
    controls = ['Besh.Open', *(r['manifestId'] for r in rows if r['catalogKey'] in UTILITY_RESOURCES or r['analysisId'] == 'anova.ancova')]
    repeated = {m['key']: [r['windowsId'] for r in rows if r['catalogKey']==m['key']] for m in methods}
    return dict(schemaVersion=1, sources={'ribbonSha256':hashlib.sha256(ribbon.read_bytes()).hexdigest(),
        'catalogSha256':hashlib.sha256(catalog.read_bytes()).hexdigest()}, categories=categories, occurrences=rows,
        summary={'buttons':sum(bool(r['windowsId']) for r in rows),
                 'methodOccurrences':sum(r['kind']=='method' and bool(r['windowsId']) for r in rows),'methods':len(methods),
                 'officeOnlyMethods':len(data.get('officeMethods', [])),
                 'utilities':len(commands),'categories':len(categories)},
        repeatedMethods={k:v for k,v in repeated.items() if len(v)>1}, omissions=[], unknownIds=[],
        currentOfficeSurface={'tab': tab.attrib['label'], 'group': group.attrib['label'],
                              'launcher': launcher.attrib['label'], 'controlIds': controls})

def projections(ledger):
    rows = ledger['occurrences']
    cs = '// Generated by tools/generate_ribbon.py; do not hand edit.\nnamespace BESHStat.OfficeAddin.Services;\n'
    cs += 'public sealed record RibbonSource(string WindowsId, string Category, string Caption, string Callback, string CatalogKey, string CommandId, string ManifestId);\n'
    cs += 'public static class GeneratedRibbonCommands { public static readonly System.Collections.Generic.IReadOnlyList<RibbonSource> All = System.Array.AsReadOnly(new RibbonSource[] {\n'
    for r in rows: cs += '    new('+', '.join(json.dumps(r[k], ensure_ascii=True) for k in ['windowsId','category','caption','callback','catalogKey','commandId','manifestId'])+'),\n'
    cs += '}); }\n'
    shorts, longs, images = {}, {}, {}

    def label(key, english, slovak):
        shorts[key] = (english, slovak)
        return f'<Label resid="{key}"/>'

    def icon(key, filename):
        sizes = (16, 32, 80)
        for size in sizes:
            images[f'{key}.{size}'] = f'https://localhost:7141/icons/{filename}-{size}.png'
        return '<Icon>' + ''.join(f'<bt:Image size="{size}" resid="{key}.{size}"/>' for size in sizes) + '</Icon>'

    def button(control_id, key, english, slovak, description, description_sk, action, icon_name=None):
        caption = label(key + '.Label', english, slovak)
        longs[key + '.Tip'] = (description, description_sk)
        tip = f'<Supertip><Title resid="{key}.Label"/><Description resid="{key}.Tip"/></Supertip>'
        return f'<Control xsi:type="Button" id="{control_id}">{caption}{tip}{icon(key, icon_name or key.lower())}{action}</Control>'

    surface = ledger['currentOfficeSurface']
    workspace = '<Group id="Besh.Workspace">' + label('Workspace.Label', surface['group'], 'Ponuka BESH Stat') + icon('Workspace', 'ribbon')
    workspace += button('Besh.Open', 'Analyse', surface['launcher'], 'Analyzovať',
                        'Choose an analysis in the task pane.', 'Vyberte analýzu na pracovnej table.',
                        '<Action xsi:type="ShowTaskpane"><SourceLocation resid="Taskpane.Url"/></Action>')
    for row in rows:
        key = row['catalogKey']
        if row['analysisId'] == 'anova.ancova':
            action = f'<Action xsi:type="ExecuteFunction"><FunctionName>{row["function"]}</FunctionName></Action>'
            workspace += button(row['manifestId'], key, row['caption'], 'Analýza kovariancie (ANCOVA)',
                                'Fit a one-way or two-way analysis of covariance.', 'Vypočítajte jednofaktorovú alebo dvojfaktorovú analýzu kovariancie.',
                                action, icon_name='analyse')
        if key in UTILITY_RESOURCES:
            slovak, description, description_sk = UTILITY_RESOURCES[key]
            action = f'<Action xsi:type="ExecuteFunction"><FunctionName>{row["function"]}</FunctionName></Action>'
            workspace += button(row['manifestId'], key, row['caption'], slovak, description, description_sk, action)
    workspace += '</Group>'

    def strings(resources):
        def attribute(value):
            return escape(value, {'"': '&quot;'})
        return ''.join(f'<bt:String id="{key}" DefaultValue="{attribute(en)}">'
                       f'<bt:Override Locale="sk-SK" Value="{attribute(sk)}"/></bt:String>'
                       for key, (en, sk) in resources.items())
    xml = '''<?xml version="1.0" encoding="UTF-8"?>
<!-- Generated development manifest. Identity/base URL preserved; sideload only. -->
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xsi:type="TaskPaneApp">
<Id>5f70b95c-dc4a-4f38-b78d-0a7348657e19</Id><Version>1.0.2.0</Version><ProviderName>BESHStatNG</ProviderName><DefaultLocale>en-US</DefaultLocale>
<DisplayName DefaultValue="BESHStatNG Office workspace"/><Description DefaultValue="BESHStatNG development analysis workspace and capability-guarded Ribbon commands."/>
<IconUrl DefaultValue="https://localhost:7141/icons/ribbon-32.png"/><HighResolutionIconUrl DefaultValue="https://localhost:7141/icons/ribbon-80.png"/>
<SupportUrl DefaultValue="https://www.beshstat.eu/beshstatng/help/latest/"/>
<Hosts><Host Name="Workbook"/></Hosts><Requirements><Sets DefaultMinVersion="1.1"><Set Name="ExcelApi" MinVersion="1.1"/></Sets></Requirements>
<DefaultSettings><SourceLocation DefaultValue="https://localhost:7141/"/></DefaultSettings><Permissions>ReadWriteDocument</Permissions>
<VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
<Requirements><bt:Sets DefaultMinVersion="1.1"><bt:Set Name="AddinCommands" MinVersion="1.1"/><bt:Set Name="SharedRuntime" MinVersion="1.1"/><bt:Set Name="CustomFunctionsRuntime" MinVersion="1.2"/></bt:Sets></Requirements>
<Hosts><Host xsi:type="Workbook"><Runtimes><Runtime resid="Taskpane.Url" lifetime="long"/></Runtimes>
<AllFormFactors><ExtensionPoint xsi:type="CustomFunctions">
<Script><SourceLocation resid="Formula.Script.Url"/></Script>
<Page><SourceLocation resid="Taskpane.Url"/></Page>
<Metadata><SourceLocation resid="Formula.Metadata.Url"/></Metadata>
<Namespace resid="Formula.Namespace"/>
</ExtensionPoint></AllFormFactors><DesktopFormFactor>
<FunctionFile resid="Taskpane.Url"/><ExtensionPoint xsi:type="PrimaryCommandSurface"><CustomTab id="Besh.Tab">
'''+workspace+label('Tab.Label',surface['tab'],surface['tab'])+'''</CustomTab></ExtensionPoint></DesktopFormFactor></Host></Hosts><Resources><bt:Images>'''
    xml += ''.join(f'<bt:Image id="{key}" DefaultValue="{url}"/>' for key, url in images.items())
    xml += '</bt:Images><bt:Urls><bt:Url id="Taskpane.Url" DefaultValue="https://localhost:7141/"/><bt:Url id="Formula.Script.Url" DefaultValue="https://localhost:7141/js/formulaFunctions.js"/><bt:Url id="Formula.Metadata.Url" DefaultValue="https://localhost:7141/formulaFunctions.json"><bt:Override Locale="sk-SK" Value="https://localhost:7141/formulaFunctions-sk.json"/></bt:Url></bt:Urls><bt:ShortStrings><bt:String id="Formula.Namespace" DefaultValue="BESH"/>'
    xml += strings(shorts)
    xml += '</bt:ShortStrings><bt:LongStrings>'+strings(longs)+'</bt:LongStrings></Resources></VersionOverrides></OfficeApp>'
    tree=ET.fromstring(xml); ET.indent(tree,space='  ')
    serialized=ET.tostring(tree,encoding='unicode')
    # xsi:type is a QName: its unprefixed value must resolve in the override namespace.
    serialized=serialized.replace(' xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"','')
    serialized=serialized.replace('<ov:VersionOverrides','<VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides"').replace('ov:','')
    return cs, '<?xml version="1.0" encoding="utf-8"?>\n'+serialized+'\n'

def main():
    parser=argparse.ArgumentParser();parser.add_argument('--check',action='store_true'); args=parser.parse_args()
    for prefix,uri in [('', 'http://schemas.microsoft.com/office/appforoffice/1.1'),('xsi','http://www.w3.org/2001/XMLSchema-instance'),('bt','http://schemas.microsoft.com/office/officeappbasictypes/1.0'),('ov','http://schemas.microsoft.com/office/taskpaneappversionoverrides')]: ET.register_namespace(prefix,uri)
    ledger=inventory(); cs,xml=projections(ledger)
    outputs={'docs/architecture/batch-04-07-ribbon-parity.json':json.dumps(ledger,indent=2,ensure_ascii=False)+'\n',
             'BESHStat.OfficeAddin/Services/GeneratedRibbonCommands.cs':cs,'BESHStat.OfficeAddin/manifest-dev.xml':xml}
    for path,content in outputs.items():
        target=ROOT/path
        if args.check:
            if not target.exists() or target.read_text(encoding='utf-8') != content: raise SystemExit('Stale generated output: '+path)
        else: target.write_text(content,encoding='utf-8',newline='\n')
    print(json.dumps(ledger['summary']))
if __name__=='__main__': main()
