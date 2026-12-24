"""actual portable SVG, examples, options and same-batch Help checks."""
import csv
import json
from pathlib import Path
import unittest
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[2]
HELP = ROOT / 'BESHStatNG_Help_MkDocs'


class FriedmanPlotsHelpTests(unittest.TestCase):
    def test_method_options_semantics_limits_and_availability_are_documented(self):
        text = (HELP/'docs/methods/friedman-test.md').read_text(encoding='utf-8-sig')
        text = ' '.join(text.replace('**', '').split())
        for term in ['Critical-difference diagram', 'Mean-rank plot', 'initially unchecked',
                     'not a confidence interval', 'not exact confidence', 'not transitive',
                     'ABC, BCD, CDE', 'ABC, CD', '60 treatments', '200 treatments',
                     'no-within-block-discrimination', 'Office writes optional plots as worksheet images', 'not native Excel screenshots']:
            self.assertIn(term, text)
        for term in ['publication-style', 'visual CD span', 'mean rank - CD/2',
                     'mean rank + CD/2', 'Span overlap does not replace', 'rank ticks remain 1..k']:
            self.assertIn(term, text)
        for page in ['data-selection.md','implementation-notes.md','whats-new.md']:
            self.assertIn('initially unchecked',
                          (HELP/'docs'/page).read_text(encoding='utf-8-sig'))

    def test_download_and_schematics_are_actual_geometry_fixtures(self):
        with (HELP/'docs/assets/data/021friedman/friedman-cd-five.csv').open() as stream:
            data = list(csv.reader(stream))
        self.assertEqual(['A','B','C','D','E'], data[0])
        self.assertEqual([['1','2','3','4','5']]*8, data[1:])
        cases = json.loads((ROOT/'BESHStat.Excel.Common.Tests/TestData/Friedman52/geometry.json').read_text())
        for filename, key, chart in [('friedman-cd-five.svg','five-0.05','cd'),('friedman-mean-four.svg','four-0.05','mean')]:
            svg = HELP/'docs/assets/images/021friedman'/filename
            reference = ROOT/'BESHStat.Excel.Common.Tests/TestData/Friedman52'/filename
            reference_bytes = reference.read_bytes()
            self.assertIn(b'data-style="04A52-publication-refresh"', reference_bytes)
            self.assertEqual(svg.read_bytes(), reference_bytes.replace(
                b'data-style="04A52-publication-refresh"', b'data-style="publication"'))
            scene = next(c for c in cases if c['key']==key)
            xml = ET.parse(svg).getroot()
            self.assertEqual('publication', xml.attrib['data-style'])
            self.assertEqual(scene['spec']['SourceIdentity'], xml.attrib['data-source'])
            primitives = {p['Id']:p for p in scene[chart]['Primitives']}
            elements = {e.attrib['id']:e for e in xml if 'id' in e.attrib}
            self.assertEqual(set(primitives),set(elements))
            for id, p in primitives.items():
                if p['Kind']=='line': self.assertEqual(p['X2'], float(elements[id].attrib['x2']))
            self.assertIn('not a native Excel screenshot', ''.join(xml.itertext()))
        five=next(c for c in cases if c['key']=='five-0.05')
        self.assertEqual([[1,2,3],[2,3,4],[3,4,5]], [g['Members'] for g in five['spec']['Groups']])


if __name__=='__main__':
    unittest.main()
