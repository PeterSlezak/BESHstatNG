"""Independent exact slopes and a SciPy-compatible Sen rank comparison."""
from collections import Counter
from fractions import Fraction
from itertools import combinations
from math import sqrt
from statistics import median, NormalDist


def fit(x, y, alpha=.05):
    slopes = sorted(Fraction(y[j] - y[i], x[j] - x[i])
                    for i, j in combinations(range(len(x)), 2) if x[j] != x[i])
    m = len(slopes)
    slope = median(slopes)
    intercept = median(map(Fraction, y)) - slope * median(map(Fraction, x))

    def correction(values):
        return sum(t * (t - 1) * (2 * t + 5) for t in Counter(values).values())

    n = len(x)
    variance = (n * (n - 1) * (2 * n + 5) - correction(x) - correction(y)) / 18
    spread = NormalDist().inv_cdf(1 - alpha / 2) * sqrt(variance)
    lower = max(1, round((m - spread) / 2))
    upper = min(m, 1 + round((m + spread) / 2))
    print("slopes", ", ".join(map(str, slopes)))
    print("slope", slope, "intercept", intercept, "X ties", n*(n-1)//2 - m)
    print("Sen ranks", lower, upper, "limits", slopes[lower - 1], slopes[upper - 1])
    print("endpoints", [(value, intercept + slope * value) for value in (min(x), max(x))])
    return slope, intercept, slopes[lower - 1], slopes[upper - 1]


assert fit((1, 1, 2, 3, 3, 4), (1, 2, 2, 4, 4, 3)) == (1, 0, -1, 2)
assert fit((1, 1, 2, 3, 5, 8), (2, 4, 4, 7, 9, 16)) == (Fraction(71, 40), Fraction(17, 16), 1, Fraction(5, 2))
assert fit(tuple(range(1, 11)), (2, 5, 4, 11, 7, 13, 16, 14, 22, 18)) == (2, 1, Fraction(5, 4), 3)
