#!/usr/bin/env python3
"""Reproduce the ordinal weighted-kappa worked example with base Python."""
from fractions import Fraction
from math import erfc, sqrt
from statistics import NormalDist

# Rows are rater 1 and columns are rater 2. Axis order is Low, Medium, High.
counts = ((8, 1, 1), (2, 5, 1), (0, 3, 9))
alpha = 0.05
size = len(counts)
pairs = sum(map(sum, counts))
proportions = tuple(tuple(Fraction(count, pairs) for count in row) for row in counts)
row_margins = tuple(map(sum, proportions))
column_margins = tuple(map(sum, zip(*proportions)))


def weight_matrix(power):
    if power == 0:
        return tuple(tuple(Fraction(row == column) for column in range(size)) for row in range(size))
    return tuple(tuple(1 - Fraction(abs(row - column), size - 1) ** power
                       for column in range(size)) for row in range(size))


def summarize(weights):
    observed = sum(weights[i][j] * proportions[i][j] for i in range(size) for j in range(size))
    expected = sum(weights[i][j] * row_margins[i] * column_margins[j]
                   for i in range(size) for j in range(size))
    kappa = (observed - expected) / (1 - expected)
    row_derivative = [sum(w * c for w, c in zip(row, column_margins)) for row in weights]
    column_derivative = [sum(w * r for w, r in zip(column, row_margins)) for column in zip(*weights)]
    gradient = tuple(tuple(
        weights[i][j] / (1 - expected)
        + (observed - 1) * (row_derivative[i] + column_derivative[j]) / (1 - expected) ** 2
        for j in range(size)) for i in range(size))
    center = sum(proportions[i][j] * gradient[i][j] for i in range(size) for j in range(size))
    variance = sum(proportions[i][j] * (gradient[i][j] - center) ** 2
                   for i in range(size) for j in range(size)) / pairs
    standard_error = sqrt(variance)
    critical = NormalDist().inv_cdf(1 - alpha / 2)
    z = float(kappa) / standard_error
    return {
        "observed": observed,
        "expected": expected,
        "kappa": kappa,
        "se": standard_error,
        "ci_lower": max(-1, float(kappa) - critical * standard_error),
        "ci_upper": min(1, float(kappa) + critical * standard_error),
        "z": z,
        "two_sided_p": erfc(abs(z) / sqrt(2)),
    }


print(f"pairs={pairs}")
for scheme, power in (("Unweighted", 0), ("Linear", 1), ("Quadratic", 2),
                      ("CicchettiAllison", 1), ("FleissCohen", 2)):
    for field, value in summarize(weight_matrix(power)).items():
        print(f"{scheme}.{field}={float(value):.17g}")
