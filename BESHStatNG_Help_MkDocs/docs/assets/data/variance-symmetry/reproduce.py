"""Reproduce the worked examples from the accompanying CSV files with SciPy."""
from collections import defaultdict
from pathlib import Path
import csv
import json
import math

import numpy as np
import scipy
from scipy import stats


ROOT = Path(__file__).resolve().parent


def read_wide(name):
    with (ROOT / name).open(newline="", encoding="utf-8") as source:
        reader = csv.reader(source)
        groups = {label: [] for label in next(reader)}
        for row in reader:
            for label, value in zip(groups, row, strict=True):
                if value:
                    groups[label].append(float(value))
    return {label: np.asarray(values) for label, values in groups.items()}


def read_long(name):
    groups = defaultdict(list)
    with (ROOT / name).open(newline="", encoding="utf-8") as source:
        for row in csv.DictReader(source):
            groups[row["Group"]].append(float(row["Value"]))
    return {label: np.asarray(values) for label, values in groups.items()}


def variance_tests(groups):
    parts = list(groups.values())
    centered = [np.abs(group - np.mean(group)) for group in parts]
    sizes = [len(group) for group in parts]
    scores = stats.rankdata(np.concatenate(centered), method="average") ** 2
    pooled_mean = np.mean(scores)
    by_group = np.split(scores, np.cumsum(sizes)[:-1])
    q = math.fsum(len(group) * (np.mean(group) - pooled_mean) ** 2 for group in by_group) / np.var(scores, ddof=1)
    fligner = stats.fligner(*parts, center="median")
    levene = stats.levene(*parts, center="median")
    bartlett = stats.bartlett(*parts)
    return {
        "unbiased_variance": {label: np.var(values, ddof=1) for label, values in groups.items()},
        "fligner": [fligner.statistic, fligner.pvalue],
        "median_levene": [levene.statistic, levene.pvalue],
        "squared_ranks": [q, stats.chi2.sf(q, len(parts) - 1)],
        "bartlett": [bartlett.statistic, bartlett.pvalue],
    }


def symmetry(values):
    sorted_values = np.sort(values)
    median = np.median(values)
    factor = (np.mean(values) - median) * math.sqrt(len(values)) / math.sqrt(math.pi / 2 - 1)
    mgg = factor / (math.sqrt(math.pi / 2) * np.mean(np.abs(values - median)))
    cm = factor / np.std(values, ddof=1)
    pairs = [(sorted_values[-i - 1] - median, median - sorted_values[i]) for i in range(len(values) // 2)]
    return dict(mgg=[mgg, 2 * stats.norm.sf(abs(mgg))], cm=[cm, 2 * stats.norm.sf(abs(cm))], pairs=pairs)


if __name__ == "__main__":
    wide = read_wide("symmetry-wide.csv")
    long = read_long("symmetry-long.csv")
    assert wide.keys() == long.keys() and all(np.array_equal(wide[label], long[label]) for label in wide)
    print(json.dumps({
        "scipy": scipy.__version__,
        "H1": variance_tests(read_wide("variance-balanced-wide.csv")),
        "H2": variance_tests(read_long("variance-unequal-long.csv")),
        "symmetry": {label: symmetry(values) for label, values in wide.items()},
        "cochran_two_groups": {"statistic": 0.8, "upper_tail": stats.beta.sf(0.8, 2, 2), "critical": stats.beta.isf(0.05 / 2, 2, 2)},
    }, indent=2))
