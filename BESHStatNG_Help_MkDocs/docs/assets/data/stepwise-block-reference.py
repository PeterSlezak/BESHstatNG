"""Reproduce the pure-effect inputs and exact grouped residual sums with Python 3."""

import argparse
import csv
from fractions import Fraction
from itertools import product
from math import gamma, log, pi
from pathlib import Path


def examples():
    factorial = list(product((-1, 1), repeat=4))
    yield (
        "interaction",
        ("Y", "A", "B", "C", "D"),
        [(100 + 5*a*b + 2*c, a, b, c, d) for a, b, c, d in factorial],
        lambda row: row[1:3],
        4,
    )
    yield (
        "quadratic",
        ("Y", "X"),
        [(30 + 3*x*x + error, x) for x in range(-2, 3) for error in (-1, 0, 1, 0)],
        lambda row: row[1],
        3,
    )
    yield (
        "triple",
        ("Y", "A", "B", "C", "D"),
        [(100 + 5*a*b*c + 2*d, a, b, c, d) for a, b, c, d in factorial],
        lambda row: row[1:4],
        8,
    )


def residual_sum(rows, group):
    observations = {}
    for row in rows:
        observations.setdefault(group(row), []).append(row[0])
    total = Fraction()
    for responses in observations.values():
        mean = Fraction(sum(responses), len(responses))
        total += sum((value - mean)**2 for value in responses)
    return total


def aic(n, rss, rank):
    return n * (log(2*pi) + 1 + log(rss/n)) + 2*(rank + 1)


def f_tail(statistic, q, d):
    # Integrate the beta CDF at d/(d + q F), substituting u = x t^2.
    x = float(d / (d + q*statistic))
    a, b = d/2, q/2
    scale = 2*x**a * gamma(a+b)/(gamma(a)*gamma(b))
    intervals = 10000
    def density(t):
        return t**(2*a-1) * (1-x*t*t)**(b-1)
    return scale * (density(0) + density(1) + sum(
        (4 if i % 2 else 2)*density(i/intervals) for i in range(1, intervals)
    )) / (3*intervals)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--write-data", type=Path)
    args = parser.parse_args()
    for name, headers, rows, group, rank in examples():
        if args.write_data:
            with (args.write_data / f"stepwise-pure-{name}.csv").open("w", newline="", encoding="utf-8") as file:
                writer = csv.writer(file, lineterminator="\n")
                writer.writerow(headers)
                writer.writerows(rows)
        # The full fitted means are the cell means for these balanced factorials.
        # For the quadratic, the five cell means lie on the exact quadratic.
        n = len(rows)
        start, full = residual_sum(rows, lambda _: 0), residual_sum(rows, group)
        q, d = rank - 1, n - rank
        statistic = ((start-full)/q)/(full/d)
        print(f"{name}: n={n}, RSS {start} -> {full}, K 2 -> {rank+1}, "
              f"AIC {aic(n, start, 1):.10f} -> {aic(n, full, rank):.10f}, "
              f"F({q},{d})={float(statistic):.10f}, p={f_tail(statistic,q,d):.12g}")


if __name__ == "__main__":
    main()
