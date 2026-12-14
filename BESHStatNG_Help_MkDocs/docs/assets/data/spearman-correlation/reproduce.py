"""Reproduce the worked examples with SciPy and labelled permutations."""

import csv
from itertools import permutations
from pathlib import Path

from scipy.stats import norm, rankdata, spearmanr
from math import atanh, sqrt, tanh


path = Path(__file__).with_name("worked-pairs.csv")
with path.open(newline="", encoding="utf-8") as data:
    examples = list(csv.DictReader(data))

for case in ("untied", "tied"):
    pairs = [(float(row["x"]), float(row["y"])) for row in examples if row["case"] == case]
    x, y = zip(*pairs)
    n = len(pairs)
    rank_x = [int(2 * rank - n - 1) for rank in rankdata(x)]
    rank_y = [int(2 * rank - n - 1) for rank in rankdata(y)]
    observed = sum(first * second for first, second in zip(rank_x, rank_y))
    dots = [sum(first * second for first, second in zip(rank_x, order)) for order in permutations(rank_y)]
    exact = tuple(sum(compare(value) for value in dots) for compare in (
        lambda value: value <= observed,
        lambda value: value >= observed,
        lambda value: abs(value) >= abs(observed),
    ))
    result = spearmanr(x, y)
    print(case, "rho", result.statistic, "t p", result.pvalue,
          "exact lower/upper/two-sided counts", exact, "/", len(dots))
    for alpha in (0.05, 0.10):
        spread = norm.isf(alpha / 2) / sqrt(n - 3)
        estimate = atanh(result.statistic)
        print("alpha", alpha, "Fisher CI", (tanh(estimate - spread), tanh(estimate + spread)))
