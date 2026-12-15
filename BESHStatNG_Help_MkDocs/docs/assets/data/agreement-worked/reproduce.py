"""Reproduce the two agreement examples with exact slope ranks and SciPy quantiles."""
from collections import Counter
import csv
from fractions import Fraction
from itertools import combinations
from math import comb, sqrt
from pathlib import Path
from statistics import median

import numpy as np
from scipy.stats import chi2, f, norm

FOLDER = Path(__file__).resolve().parent


def emit(case, **results):
    for name, value in results.items():
        print(f"{case}.{name}\t{float(value):.17g}")


def passing_bablok(grouped):
    with (FOLDER / "passing-bablok.csv").open(newline="", encoding="utf-8") as file:
        data = [(Fraction(x), Fraction(y), group) for x, y, group in list(csv.reader(file))[1:]]
    slopes = []
    for (x1, y1, g1), (x2, y2, g2) in combinations(data, 2):
        if grouped and g1 == g2:
            continue
        if x1 == x2:
            raise ValueError("This worked reference is for distinct X values.")
        slope = (y2 - y1) / (x2 - x1)
        if slope != -1:
            slopes.append(slope)
    slopes.sort()
    shift = sum(slope < -1 for slope in slopes)
    m = len(slopes)
    rank_var = lambda n: comb(n, 2) + Fraction(2 * comb(n, 3), 3)
    variance = rank_var(len(data))
    if grouped:
        variance -= sum(rank_var(n) for n in Counter(row[2] for row in data).values())
    c = norm.isf(.025) * sqrt(variance)
    lower = round((m - c) / 2)
    upper = m - lower + 1
    assert 1 <= lower + shift <= upper + shift <= m
    med = (slopes[shift + (m - 1) // 2] + slopes[shift + m // 2]) / 2
    lo, hi = slopes[lower + shift - 1], slopes[upper + shift - 1]
    intercept_at = lambda b: median([y - b*x for x, y, _ in data])
    emit("pb.grouped" if grouped else "pb.classical", pairs=m, slope=med,
         slope_lower=lo, slope_upper=hi, intercept=intercept_at(med),
         intercept_lower=intercept_at(hi), intercept_upper=intercept_at(lo))


def icc(alpha=.05):
    x = np.loadtxt(FOLDER / "icc.csv", delimiter=",", skiprows=1)
    n, k = x.shape
    x = x - x.mean()
    row = x.mean(axis=1, keepdims=True)
    col = x.mean(axis=0, keepdims=True)
    target = k * (row**2).sum() / (n - 1)
    rater = n * (col**2).sum() / (k - 1)
    within = ((x - row)**2).sum() / (n * (k - 1))
    residual = ((x - row - col)**2).sum() / ((n - 1) * (k - 1))
    emit("icc.anova", target=target, rater=rater, within=within, residual=residual)
    for model in (1, 2, 3):
        error = within if model == 1 else residual
        df = (n if model == 1 else n - 1) * (k - 1)
        ratio = target / error
        ratios = [ratio, ratio / f.isf(alpha/2, n - 1, df), ratio / f.isf(1-alpha/2, n - 1, df)]
        adjustment = (rater / error - 1) / n if model == 2 else 0
        component = max(0, (rater-error)/n) if model == 2 else 0
        variance = error + component
        contribution = (2*rater**2/(k-1) + 2*error**2/df) / n**2 if component > 0 else 0
        rc_df = 2*variance**2 / (2*error**2/df + contribution)
        for avg in (False, True):
            offset = adjustment if avg else k-1+k*adjustment
            estimate, lo, hi = [(q-1)/(q+offset) for q in ratios]
            sem = sqrt(variance / (k if avg else 1))
            rc = sqrt(2)*norm.isf(alpha/2)*sem
            emit(f"icc.{model}{'k' if avg else '1'}", estimate=estimate, lower=lo, upper=hi,
                 sem=sem, rc=rc, rc_lower=rc*sqrt(rc_df/chi2.isf(alpha/2, rc_df)),
                 rc_upper=rc*sqrt(rc_df/chi2.isf(1-alpha/2, rc_df)))


def corrective_examples():
    for name, x, y in (
        ("negative", range(-19, -11), [2, 5, 5, 8, 7, 10, 9, 13]),
        ("vertical", [1, 1, 1, 1, 2, 3, 4, 5], [3, 4, 5, 6, 6, 8, 10, 12]),
    ):
        pairs = list(zip(x, y, strict=True))
        slopes = []
        for (xa, ya), (xb, yb) in combinations(pairs, 2):
            if (xa, ya) == (xb, yb):
                continue
            slope = float("inf") if xa == xb else Fraction(yb - ya, xb - xa)
            if slope != -1:
                slopes.append(slope)
        slopes.sort()
        m = len(slopes)
        k = sum(slope < -1 for slope in slopes)
        b = median([slopes[(m - 1) // 2 + k], slopes[m // 2 + k]])
        a = median([yi - b * xi for xi, yi in pairs])
        n = len(pairs)
        k1 = round((m - norm.isf(.025) * sqrt(n * (n - 1) * (2 * n + 5) / 18)) / 2)
        lo, hi = slopes[k1 + k - 1], slopes[m - k1 + k]
        if name == "negative":
            emit("corrective.pb.negative", slope=b, intercept=a, lower=median([yi - lo * xi for xi, yi in pairs]),
                 upper=median([yi - hi * xi for xi, yi in pairs]))
        else:
            emit("corrective.pb.vertical", slope=b, intercept=a, slope_lower=lo,
                 slope_upper_unbounded=int(hi == float("inf")), intercept_upper=median([yi - lo * xi for xi, yi in pairs]))
    point = Fraction(1, 2)
    error = Fraction(4, 3)
    offset = -error / 4
    lower_target = point / f.isf(.025, 3, 3)
    emit("corrective.icc.pole", estimate=(point - error) / (point + offset), interval_unavailable=int(lower_target <= -offset))

    # Evaluate the model on the exact binary64 values consumed by the worksheet.
    x = [[Fraction(value) for value in row] for row in [
        [100000000, 100000004, 100000009], [100000001, 100000005, 100000010],
        [100000002, 100000006, 100000011], [100000003, 100000007, 100000012.00000003]]]
    n, k = len(x), len(x[0])
    rows = [sum(row) / k for row in x]
    columns = [sum(column) / n for column in zip(*x, strict=True)]
    grand = sum(rows) / n
    ms_target = k * sum((value - grand)**2 for value in rows) / (n - 1)
    within = sum((x[i][j] - rows[i])**2 for i in range(n) for j in range(k)) / (n * (k - 1))
    interaction = sum((x[i][j] - rows[i] - columns[j] + grand)**2 for i in range(n) for j in range(k))
    residual = interaction / ((n - 1) * (k - 1))
    emit("corrective.icc.small_residual", residual=residual, rc=norm.isf(.025) * sqrt(2 * residual),
         icc11=(ms_target - within)/(ms_target + (k - 1)*within), icc1k=(ms_target-within)/ms_target)


if __name__ == "__main__":
    passing_bablok(False)
    passing_bablok(True)
    icc()
    corrective_examples()
