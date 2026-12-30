"""code/Help crosswalk and local generated-link checks; no native UI."""
import csv
import json
from html.parser import HTMLParser
from pathlib import Path
import statistics
import subprocess
import sys
import tempfile
import unittest
from violin_control_contract import assert_default_off_controls
from urllib.parse import unquote, urlsplit


ROOT = Path(__file__).resolve().parents[2]
DOCS = ROOT / 'BESHStatNG_Help_MkDocs/docs'


class Links(HTMLParser):
    def __init__(self):
        super().__init__()
        self.ids = set()
        self.links = []

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if 'id' in attrs:
            self.ids.add(attrs['id'])
        for key in ('href', 'src'):
            if key in attrs:
                self.links.append(attrs[key])


class ViolinConnectionsDocumentationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temporary = tempfile.TemporaryDirectory(prefix='beshstatng-violin-help-')
        cls.site = Path(cls.temporary.name) / 'site'
        built = subprocess.run([sys.executable, '-B', '-m', 'mkdocs', 'build', '--strict',
                                '-f', str(DOCS.parent / 'mkdocs.latest.yml'), '--site-dir', str(cls.site)],
                               cwd=ROOT, capture_output=True, text=True, timeout=120)
        if built.returncode:
            cls.temporary.cleanup()
            raise AssertionError(built.stdout + built.stderr)

    @classmethod
    def tearDownClass(cls):
        cls.temporary.cleanup()

    def test_downloads_and_executed_contract_snapshot_agree(self):
        folder = DOCS / 'assets/data/114violinplot'
        with (folder / 'violin-connections-long.csv').open(newline='') as stream:
            rows = list(csv.DictReader(stream))
        groups = {}
        for row in rows:
            groups.setdefault(row['Group'], []).append(float(row['Value']))
        self.assertEqual(['Z', 'A', 'M'], list(groups))
        with (folder / 'violin-connections-wide.csv').open(newline='') as stream:
            wide = list(csv.DictReader(stream))
        self.assertEqual(groups, {name: [float(row[name]) for row in wide if row[name]] for name in groups})
        snapshot = json.loads((ROOT / 'BESHStat.Excel.Common.Tests/TestData/Violin49/all-on.json').read_text())
        for series, function in zip(snapshot['series'], [statistics.mean, min, max]):
            self.assertEqual([function(v) for v in groups.values()], [p['y'] for p in series['points']])
        help_text = (DOCS / 'methods/violin-plot.md').read_text(encoding='utf-8-sig')
        for row in ('| Z (1) | 1, 3 | 2 | 2 | 1 | 3 |',
                    '| A (2) | 10, 12, 14 | 3 | 12 | 10 | 14 |',
                    '| M (3) | -4, 0 | 2 | -2 | -4 | 0 |'):
            self.assertIn(row, help_text)

    def test_labels_defaults_options_metadata_and_availability(self):
        designer = (ROOT / 'BESHstatNG/src/UI/UibyID.Designer.vb').read_text(encoding='utf-8-sig')
        common = (ROOT / 'BESHStat.Excel.Common/src/Analysis/ViolinConnectionSpec.vb').read_text()
        help_text = (DOCS / 'methods/violin-plot.md').read_text(encoding='utf-8-sig')
        metadata = (DOCS / '_meta/methods.yml').read_text(encoding='utf-8-sig')
        office_editor = (ROOT / 'BESHStat.OfficeAddin/Components/OptionEditors/DistributionPlotEditor.razor').read_text(encoding='utf-8-sig')
        all_ui_source = '\n'.join(p.read_text(encoding='utf-8-sig')
                                  for p in (ROOT / 'BESHstatNG/src/UI').glob('UibyID*.vb'))
        assert_default_off_controls(self, designer, all_ui_source)
        for role in ('Means', 'Minima', 'Maxima'):
            self.assertIn(f'Connect{role} As Boolean = False', common)
            self.assertIn(f'| Connect {role.lower()} | Cleared |', help_text)
            self.assertIn(f'Connect {role.lower()}', metadata)
            office_control = next(line for line in office_editor.splitlines()
                                  if f'id="violin-connect-{role.lower()}"' in line)
            self.assertIn(f'checked="@Draft.Options.Connect{role}"', office_control)
        self.assertIn('no connecting line', help_text)
        self.assertIn('one violin and no connecting line', ' '.join(help_text.split()))
        self.assertIn('The Office pane and the Windows dialog offer the three independent controls.', help_text)
        self.assertIn('Allow static worksheet images if an editable chart is unavailable', help_text)
        self.assertNotIn('The Office development pane does not offer the connecting-line controls.', help_text)
        self.assertEqual(8, sum(line.startswith(('| Cleared | Cleared |', '| Cleared | Selected |',
                                               '| Selected | Cleared |', '| Selected | Selected |'))
                                for line in help_text.splitlines()))

    def test_default_guards_reject_checked_states_and_bound_controls(self):
        designer = (ROOT / 'BESHstatNG/src/UI/UibyID.Designer.vb').read_text(encoding='utf-8-sig')
        source = '\n'.join(p.read_text(encoding='utf-8-sig')
                           for p in (ROOT / 'BESHstatNG/src/UI').glob('UibyID*.vb'))
        for role in ('Means', 'Minima', 'Maxima'):
            assert_default_off_controls(self, designer, source + f'\nme.cbViolinConnect{role}.checked = false\n')
            for wrong in (f'\nMe.cbViolinConnect{role}.Checked = True\n',
                          f'\nme.cbViolinConnect{role}.checked = true\n',
                          f'\nMe.cbViolinConnect{role}.CheckState = CheckState.Indeterminate\n',
                          f'\nme.cbViolinConnect{role}.checkstate = checkstate.indeterminate\n',
                          f'\nMe.cbViolinConnect{role}.DataBindings.Add(binding)\n',
                          f'\nme.cbViolinConnect{role}.databindings.Add(binding)\n',
                          f'\nwith me.cbViolinConnect{role}\n    .checked = true\nend with\n',
                          f'\nwith cbViolinConnect{role}\n    .databindings.Add(binding)\nend with\n'):
                with self.subTest(role=role, wrong=wrong), self.assertRaises(AssertionError):
                    assert_default_off_controls(self, designer, source + wrong)

    def test_local_links_and_anchors_in_all_affected_built_pages(self):
        site = self.site
        for slug in ('methods/violin-plot', 'data-selection', 'whats-new'):
            page = site / slug / 'index.html'
            self.assertTrue(page.is_file(), 'Run the strict MkDocs build first')
            parser = Links()
            parser.feed(page.read_text(encoding='utf-8'))
            for link in parser.links:
                parts = urlsplit(link)
                if parts.scheme or parts.netloc or parts.path.startswith('/'):
                    continue
                target = (page.parent / unquote(parts.path)).resolve() if parts.path else page
                if target.is_dir():
                    target /= 'index.html'
                self.assertTrue(target.is_file(), f'{slug}: {link}')
                if parts.fragment and target.suffix == '.html':
                    anchors = Links()
                    anchors.feed(target.read_text(encoding='utf-8'))
                    self.assertIn(unquote(parts.fragment), anchors.ids, f'{slug}: {link}')


if __name__ == '__main__':
    unittest.main()
