"""04A.50 independent ascending average-rank reference; standard library only."""
import csv
from fractions import Fraction
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / 'BESHStatNG_Help_MkDocs/docs/assets/data/021friedman'


def average_ranks(block):
    ordered = sorted(enumerate(block), key=lambda item: item[1])
    ranks = [None] * len(block)
    start = 0
    while start < len(block):
        end = start + 1
        while end < len(block) and ordered[end][1] == ordered[start][1]:
            end += 1
        average = Fraction(start + 1 + end, 2)  # mean of occupied one-based ranks
        for position in range(start, end):
            ranks[ordered[position][0]] = average
        start = end
    return ranks


def reference(filename):
    with (DATA / filename).open(newline='', encoding='utf-8') as stream:
        reader = csv.reader(stream)
        names = next(reader)
        rows = list(reader)
    admitted = [(i + 1, [Fraction(cell) for cell in row]) for i, row in enumerate(rows) if all(row)]
    ranks = [average_ranks(row) for _, row in admitted]
    sums = [sum(column) for column in zip(*ranks)]
    count = len(admitted)
    assert sum(sums) == count * len(names) * (len(names) + 1) / 2
    return dict(treatments=names, admitted_blocks=[i for i, _ in admitted],
                ranks=[[float(v) for v in row] for row in ranks],
                sums=list(map(float, sums)), means=[float(v / count) for v in sums],
                total=float(sum(sums)))


def main():
    worked = reference('friedman-sum-ranks.csv')
    missing = reference('friedman-sum-ranks-missing.csv')
    assert worked['ranks'] == [[1, 2, 3], [2.5, 2.5, 1], [3, 1.5, 1.5], [2, 2, 2]]
    assert worked['sums'] == [8.5, 8, 7.5] and worked['means'] == [2.125, 2, 1.875]
    assert missing['admitted_blocks'] == [1, 3, 4] and missing['sums'] == [6, 5.5, 6.5]
    print(json.dumps(dict(orientation='ascending within each admitted block; average ties',
                         worked=worked, missing=missing), indent=2))


if __name__ == '__main__':
    main()
