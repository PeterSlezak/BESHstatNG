"""Guard the accepted default-off checkbox route without requiring a redundant assignment."""
import re

CONTROL_LABELS = {'Means': 'Connect means', 'Minima': 'Connect min', 'Maxima': 'Connect max'}


def assert_default_off_controls(test, designer, all_ui_source):
    # CheckBox.Checked defaults false (independently verified installed net48
    # reference metadata); legacy compiled guard also checks that default metadata.
    for role, label in CONTROL_LABELS.items():
        control = 'cbViolinConnect' + role
        creation = rf'^\s*Me\.{control} = New System\.Windows\.Forms\.CheckBox\(\)\s*$'
        test.assertEqual(1, len(re.findall(creation, designer, re.M | re.I)), control)
        text_values = re.findall(rf'\b(?:Me\.)?{control}\.Text\s*=\s*"([^"]*)"', designer, re.I)
        test.assertEqual([label], text_values, control)
        assignments = re.findall(rf'\b(?:Me\.)?{control}\.(Checked|CheckState)\s*=\s*([^\r\n:]+)', all_ui_source, re.I)
        for block in re.findall(rf'^\s*With\s+(?:Me\.)?{control}\b(.*?)^\s*End\s+With\b', all_ui_source, re.M | re.S | re.I):
            assignments += re.findall(r'(?<!\w)\.(Checked|CheckState)\s*=\s*([^\r\n:]+)', block, re.I)
            test.assertIsNone(re.search(r'\.DataBindings\b', block, re.I), control)
        for property_name, value in assignments:
            value = value.split("'", 1)[0].strip()
            if property_name.casefold() == 'checked':
                test.assertEqual('false', value.casefold(), control)
            else:
                test.assertIsNotNone(re.fullmatch(r'(?:(?:System\.Windows\.Forms\.)?CheckState\.)Unchecked', value, re.I), control)
        test.assertIsNone(re.search(rf'\b{control}\.DataBindings\b', all_ui_source, re.I), control)
        test.assertIsNone(re.search(rf'ApplyResources\s*\(\s*(?:Me\.)?{control}\b', all_ui_source, re.I), control)
