"""Read-only validation of maintained documentation coverage and source contracts."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import xml.etree.ElementTree as ET

import yaml
import generate_udf_docs_v2 as udf

ROOT = Path(__file__).resolve().parent.parent
INVENTORY = ROOT / 'docs/architecture/manifests/documentation-reconciliation.json'
BACKLOG = ROOT / 'docs/architecture/manifests/documentation-backlog.json'
STATUSES = {'MATCH', 'CORRECTED', 'OPEN_IMPLEMENTATION', 'OPEN_EVIDENCE', 'NOT_APPLICABLE'}


def validate(document: dict, root: Path = ROOT) -> list[str]:
    problems = []
    catalog = yaml.safe_load((root / 'BESHStatNG_Help_MkDocs/docs/_meta/methods.yml').read_text(encoding='utf-8'))
    methods = {m['key']: m for m in catalog['methods']}
    items = document.get('items', [])
    ids = [row.get('id') for row in items]
    if any(not isinstance(x, str) or not x for x in ids) or len(set(ids)) != len(ids):
        problems.append('Inventory identities must be nonempty and unique')
    for row in items:
        if row.get('status') not in STATUSES or not row.get('disposition'):
            problems.append('Missing status/disposition: ' + str(row.get('id')))
        for field in ('source', 'docs'):
            if not isinstance(row.get(field), list) or not row[field]:
                problems.append('Missing source/documentation locators: ' + str(row.get('id')))
        for source in row.get('source', []):
            path = Path(source.get('path', ''))
            if path.is_absolute() or '..' in path.parts or not (root / path).is_file():
                problems.append('Invalid source locator: ' + str(source))
            elif 'line' in source and not 1 <= source['line'] <= len((root / path).read_text(encoding='utf-8-sig').splitlines()):
                problems.append('Invalid source line: ' + str(source))
        for location in row.get('docs', []):
            path = Path(location.split('#', 1)[0])
            if path.is_absolute() or '..' in path.parts or not (root / path).is_file():
                problems.append('Invalid documentation locator: ' + location)
    for kind in ('catalog', 'method_semantics'):
        covered = {x.get('method_key') for x in items if x.get('kind') == kind}
        if covered != set(methods):
            problems.append(kind + ' coverage differs from canonical methods')
    for row in (x for x in items if x.get('kind') == 'catalog'):
        method = methods.get(row.get('method_key'))
        if method is None:
            continue
        expected = dict(title=method['title'], slug=method['slug'], categories=method['categories'],
                        analysis_id=method.get('analysisId'), ribbon_ids=method['ribbonIds'],
                        forms=method.get('forms', []), udf_names=method.get('udfNames', []))
        if row.get('actual_behavior') != expected:
            problems.append('Metadata identity/availability drift: ' + method['key'])
    ribbon = ET.parse(root / 'BESHstatNG/Resources/RibbonXML.xml').getroot()
    buttons = {e.attrib['id']: e.attrib for e in ribbon.iter() if e.tag.rsplit('}', 1)[-1] == 'button'}
    rows = {x['route_or_option']: x for x in items if x.get('kind') == 'ribbon'}
    if set(rows) != set(buttons):
        problems.append('Ribbon occurrence coverage differs from source')
    for key in set(rows) & set(buttons):
        if rows[key]['actual_behavior']['callback'] != buttons[key]['onAction']:
            problems.append('Ribbon callback drift: ' + key)
    declarations = {doc.excel_name: doc for path in (root / 'BESHstatNG/src/ExcelUDFs').rglob('*.vb')
                    for doc in udf.parse_udfs_from_vb(path)}
    exports = {x['export']: x for x in items if x.get('kind') == 'export'}
    if set(exports) != set(declarations):
        problems.append('Worksheet export coverage differs from source')
    for name in set(exports) & set(declarations):
        actual = declarations[name].signature
        listed = exports[name]['parameter_contract']
        if [(p.name, p.vb_type, p.optional, p.default) for p in actual] != [
                (p['name'], p['vb_type'], p['optional'], p['declaration_default']) for p in listed]:
            problems.append('Ordered worksheet argument/default drift: ' + name)
    arguments = [x for x in items if x.get('kind') == 'argument']
    expected_arguments = {'export:' + name + '/argument:' + p.name for name, doc in declarations.items() for p in doc.signature}
    if {x['id'] for x in arguments} != expected_arguments:
        problems.append('Worksheet argument coverage differs from declarations')
    expected_routes = {'Home': ''}
    expected_routes.update({m['key']: 'methods/' + m['slug'] + '/' for m in catalog['methods']})
    expected_routes.update({p['key']: p['slug'] + '/' for p in catalog['pages']})
    routes = {x['route_or_option']: x['actual_behavior']['path'] for x in items if x.get('kind') == 'help_route'}
    if routes != expected_routes:
        problems.append('Programmable Help route coverage/identity differs from source')
    return problems


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--inventory', type=Path, default=INVENTORY)
    parser.add_argument('--backlog', type=Path, default=BACKLOG)
    args = parser.parse_args()
    document = json.loads(args.inventory.read_text(encoding='utf-8'))
    backlog = json.loads(args.backlog.read_text(encoding='utf-8'))
    problems = validate(document)
    expected = {x['id'] for x in document['items'] if x['status'] in {'OPEN_IMPLEMENTATION', 'OPEN_EVIDENCE'}}
    if {x['id'] for x in backlog['items']} != expected:
        problems.append('Open dispositions differ between inventory and backlog')
    print(json.dumps({'pass': not problems, 'coverage': document.get('coverage'), 'problems': problems}, indent=2))
    return int(bool(problems))


if __name__ == '__main__':
    raise SystemExit(main())
