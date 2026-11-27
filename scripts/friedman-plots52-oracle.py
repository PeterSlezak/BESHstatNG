"""Independent maximal-clique/coordinate oracle for actual 04A.52 capture JSON.

No statistical solver or production sliding-window algorithm is reproduced.
Small graphs use exhaustive subsets. Large graphs check all bars and pair
coverage, bounded enumeration of maximality by attempted one-vertex extensions.
Usage: python -B scripts/friedman-plots52-oracle.py capture-directory report.json
"""
import itertools
import json
import math
from pathlib import Path
import sys
import xml.etree.ElementTree as ET


def check(folder):
    cases = json.loads((folder / 'geometry.json').read_text(encoding='utf-8-sig'))
    receipts = []
    for case in cases:
        result, spec = case['result'], case['spec']
        points, groups = spec['Points'], spec['Groups']
        ids = {t['Ordinal'] for t in result['Treatments']}
        edges = {frozenset((p['FirstTreatment']['Ordinal'], p['SecondTreatment']['Ordinal']))
                 for p in result['Comparisons'] if not p['Reject']}
        actual = {frozenset(g['Members']) for g in groups}
        assert len(actual) == len(groups)
        assert spec['CD'] == result['CriticalDifference'] and spec['Alpha'] == result['Alpha']
        assert [p['Ordinal'] for p in points] == [t['Ordinal'] for t in sorted(
            result['Treatments'], key=lambda t: (t['MeanRank'], t['SumRank'], t['Ordinal']))]
        clique = lambda s: all(frozenset(p) in edges for p in itertools.combinations(s, 2))
        if len(ids) <= 10:
            candidates = [frozenset(s) for n in range(2, len(ids)+1)
                          for s in itertools.combinations(sorted(ids), n) if clique(s)]
            expected = {s for s in candidates if not any(s < other for other in candidates)}
            assert actual == expected, (case['key'], actual, expected)
        for g in groups:
            members = frozenset(g['Members'])
            assert clique(members) and len(members) >= 2
            assert not any(clique(members | {v}) for v in ids - members)
            ranks = [p['MeanRank'] for p in points if p['Ordinal'] in members]
            assert (g['LeftRank'], g['RightRank']) == (min(ranks), max(ranks))
        covered = {frozenset(p) for s in actual for p in itertools.combinations(s, 2)}
        assert covered == edges, case['key']
        assert len({g['Lane'] for g in groups}) == len(groups)
        for name in ['cd', 'mean']:
            scene = case[name]
            primitives = {p['Id']: p for p in scene['Primitives']}
            axis, ruler = primitives['rank-axis'], primitives['cd-ruler']
            scale = (axis['X2']-axis['X'])/(spec['TreatmentCount']-1)
            assert scale > 0
            assert math.isclose(ruler['X2']-ruler['X'], spec['CD']*scale, rel_tol=2e-14, abs_tol=2e-12)
            assert sum(p['Role']=='rank-tick' for p in primitives.values()) == len(ids)
            for point in points:
                marker = primitives[f"marker-{point['Ordinal']}"]
                assert math.isclose(marker['X'], axis['X']+(point['MeanRank']-1)*scale, abs_tol=2e-12)
                assert primitives[f"label-{point['Ordinal']}"]['Text'] == point['Label']
                label = primitives[f"label-{point['Ordinal']}"]
                assert label['X']+label['X2'] < axis['X']
                if name=='mean':
                    span=primitives[f"span-{point['Ordinal']}"]
                    assert math.isclose(span['X2']-span['X'], spec['CD']*scale, rel_tol=2e-14, abs_tol=2e-12)
                    assert math.isclose((span['X']+span['X2'])/2, marker['X'], abs_tol=2e-12)
                    assert span['Y']==marker['Y'] and 'not a confidence interval' in span['Text']
                    assert span['X']>=label['X']+label['X2'] and span['X2']<=scene['Width']-39
            assert sum(p['Role']=='visual-cd-span' for p in primitives.values())==(len(ids) if name=='mean' else 0)
            if name=='cd':
                for i,g in enumerate(groups):
                    bar=primitives[f'group-{i}']
                    assert math.isclose(bar['X'], axis['X']+(g['LeftRank']-1)*scale, abs_tol=2e-12)
                    assert math.isclose(bar['X2'], axis['X']+(g['RightRank']-1)*scale, abs_tol=2e-12)
            for p in primitives.values():
                assert all(math.isfinite(p[n]) for n in ['X','X2','Y','Y2'])
                if p['Kind']=='text': assert p['Y']+p['Y2'] <= scene['Height']
            svg = ET.parse(folder / f"{case['key']}-{name}.svg").getroot()
            assert svg.attrib['data-source'] == spec['SourceIdentity']
            assert svg.attrib['data-style']=='04A52-publication-refresh'
            svg_ids = {v.attrib['id']: v for v in svg if 'id' in v.attrib}
            assert set(svg_ids) == set(primitives)
            for key, p in primitives.items():
                node = svg_ids[key]
                if p['Kind']=='line':
                    for attr, field in [('x1','X'),('y1','Y'),('x2','X2'),('y2','Y2')]:
                        assert float(node.attrib[attr]) == p[field]
                elif p['Kind']=='text':
                    assert node.text == p['Text']
                    assert node.attrib['font-family']=='Arial'
                    assert float(node.attrib['font-size'])==(18 if p['Role']=='title' else 14 if p['Role'] in ['treatment-label','cd-ruler-label'] else 13 if p['Role']=='group-membership' else 12)
                elif p['Kind']=='circle':
                    assert float(node.attrib['r'])==5 and node.attrib['fill']=='#242424'
                if p['Kind']=='line':
                    assert float(node.attrib['stroke-width'])==p['Weight']
                    assert node.attrib['stroke']==('#e4e4e4' if p['Role']=='rank-grid' else '#888888' if p['Role'].startswith('visual-cd-span') else '#333333')
        receipts.append(dict(case=case['key'], treatments=len(ids), pairs=len(result['Comparisons']),
                             maximal_groups=[sorted(s) for s in sorted(actual, key=lambda s: tuple(sorted(s)))],
                             oracle='exhaustive subsets' if len(ids)<=10 else 'all-pair coverage and every single-vertex extension',
                             status='PASS'))
    return receipts


if __name__ == '__main__':
    output = check(Path(sys.argv[1]))
    Path(sys.argv[2]).write_text(json.dumps(output, indent=2)+'\n')
    print(f'{len(output)} actual inference/spec/SVG captures PASS')
