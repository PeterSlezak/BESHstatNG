"""Reproduce the worked examples with Python 3 and SciPy."""
import csv
from itertools import product
from pathlib import Path
from statistics import median

from scipy.stats import binomtest, norm, rankdata


def calculate(differences, alpha=0.05):
    nonzero = [d for d in differences if d != 0]
    ranks = [int(2 * rank) for rank in rankdata([abs(d) for d in nonzero])]
    n, m = len(differences), len(nonzero)
    walsh = sorted((d + other) / 2 for i, d in enumerate(differences) for other in differences[i:])
    observed = sum(rank for rank, d in zip(ranks, nonzero) if d > 0)
    total = sum(ranks)
    estimate = median(walsh)
    if m == 0:
        return (n, m, 0, None, 1, None, None, None, estimate, None, None, None, 1)
    # Enumerate assignments for these small worked examples.
    if m > 15:
        raise ValueError("This example enumerates at most 15 nonzero differences.")
    masses = [sum(rank * sign for rank, sign in zip(ranks, signs)) for signs in product((0, 1), repeat=m)]
    deviation = (observed - total / 2) / 2
    z = ((deviation > 0) - (deviation < 0)) * max(0, abs(deviation) - 0.5) / ((sum(rank**2 for rank in ranks) / 16) ** 0.5)
    count = len(masses)
    exact = [
        sum(abs(2 * value - total) >= abs(2 * observed - total) for value in masses),
        sum(value <= observed for value in masses),
        sum(value >= observed for value in masses),
    ]
    lower = upper = attained = None
    if n >= 4 and m == n and len(set(ranks)) == m:
        candidates = [
            (k, sum(value <= 2 * k for value in masses))
            for k in range(total // 2 + 1)
        ]
        attainable = [(k, mass) for k, mass in candidates if mass <= count * alpha / 2]
        if attainable:
            k, mass = attainable[-1]
            lower, upper = walsh[k], walsh[-k - 1]
            attained = 1 - 2 * mass / count
    sign_p = binomtest(sum(d > 0 for d in nonzero), m).pvalue
    return (n, m, observed / 2, z, 2 * norm.sf(abs(z)), *(value / count for value in exact),
            estimate, lower, upper, attained, sign_p)


def main():
    cases = {}
    with Path(__file__).with_name("worked-pairs.csv").open(newline="", encoding="utf-8") as data:
        for row in csv.DictReader(data):
            admitted = cases.setdefault(row["scenario"], [])
            if row["first"] and row["second"]:
                admitted.append((int(row["physical_row"]), float(row["first"]) - float(row["second"])))
    header = ("scenario", "rows", "n", "m", "wplus", "z", "normal_p", "exact_two", "exact_lower",
              "exact_upper", "hl", "lower", "upper", "attained", "sign_p")
    print(",".join(header))
    for scenario, pairs in cases.items():
        rows, differences = zip(*pairs)
        values = calculate(differences)
        print(",".join((scenario, "|".join(map(str, rows)), *("NA" if value is None else str(value) for value in values))))


if __name__ == "__main__":
    main()
