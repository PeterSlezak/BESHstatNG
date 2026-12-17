"""Cochran's Q for six complete binary blocks."""
from fractions import Fraction
from math import exp

rows = [(1, 0, 0), (1, 1, 0), (1, 0, 1), (0, 1, 0), (1, 1, 1), (0, 0, 0)]
totals = list(map(sum, zip(*rows)))
row_totals = list(map(sum, rows))
total, k = sum(totals), len(totals)
denominator = k * total - sum(value ** 2 for value in row_totals)
q = Fraction((k - 1) * (k * sum(value ** 2 for value in totals) - total ** 2), denominator)
p = exp(-float(q) / 2)
assert (totals, denominator, q) == ([4, 3, 2], 8, Fraction(3, 2))
print(f"Treatment totals {totals}, Q = {q}, df = 2, p = {p:.15g}")

# Forty identical informative blocks give Q = 80 with two degrees of freedom.
tail = exp(-40)
assert abs(tail / 4.248354255291589e-18 - 1) < 1e-14
print(f"Q = 80, df = 2, p = {tail:.17g}")
