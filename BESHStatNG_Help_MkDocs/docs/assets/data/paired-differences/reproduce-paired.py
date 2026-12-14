"""Reproduce the paired fixtures using SciPy and explicit worksheet-row alignment."""

import csv
import json
import math
from pathlib import Path
import statistics
import sys

import scipy
from scipy import stats


def keyed(first_row, values):
    return dict(enumerate(values, first_row))


def sas_cdf(values, probability):
    ordered = sorted(values)
    rank = len(ordered) * probability
    if rank.is_integer():
        return (ordered[int(rank) - 1] + ordered[int(rank)]) / 2
    return ordered[math.ceil(rank) - 1]


def evaluate(first, second):
    rows = [row for row in sorted(first.keys() & second.keys())
            if first[row] is not None and second[row] is not None]
    left = [first[row] for row in rows]
    right = [second[row] for row in rows]
    differences = [a-b for a,b in zip(left,right,strict=True)]
    sample_sd = statistics.stdev(differences)
    se = sample_sd / math.sqrt(len(differences))
    test = stats.ttest_rel(left,right)
    checked_p = 2*stats.t.sf(abs(statistics.mean(differences)/se),len(differences)-1)
    assert math.isclose(test.pvalue,checked_p,rel_tol=1e-14)
    q1, median, q3 = [sas_cdf(differences, p) for p in (0.25, 0.5, 0.75)]
    span = q3-q1
    ordinary = [d for d in differences if q1-1.5*span <= d <= q3+1.5*span]
    outliers = [{'row':row,'difference':d} for row,d in zip(rows,differences,strict=True) if d not in ordinary]
    sw = stats.shapiro(differences) if len(differences) >= 3 else None
    return dict(rows=rows, first=left, second=right, differences=differences, n=len(rows),
                mean=statistics.mean(differences), sd=sample_sd, se=se, df=len(rows)-1,
                t=float(test.statistic), p=float(test.pvalue),
                sw=None if sw is None else dict(w=float(sw.statistic), p=float(sw.pvalue)),
                box=dict(q1=q1, median=median, q3=q3, low=min(ordinary), high=max(ordinary),outliers=outliers))


file = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name('missing-pairs.csv')
with file.open(encoding='utf-8-sig',newline='') as stream:
    pairs = list(csv.DictReader(stream))
p1 = [keyed(21,[float(pair[role]) if pair[role] else None for pair in pairs]) for role in ('Before','After')]
fixtures = {
    'missing':p1,
    'overlap':(keyed(20,[999,888,9,13,15,20]),keyed(22,[8,14,12,17,777,666])),
    'whole_column':(keyed(2,[10,None,20,30]),keyed(2,[8,6,None,21])),
    'outlier':(keyed(31,[11,12,13,14,60]),keyed(31,[10,10,10,10,10])),
    'swapped':tuple(reversed(p1)),
}
print(json.dumps(dict(python=sys.version.split()[0],scipy=scipy.__version__,
                      fixtures={key:evaluate(*inputs) for key,inputs in fixtures.items()}), indent=2))
