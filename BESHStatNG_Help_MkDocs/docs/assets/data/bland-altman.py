"""Reproduce the ordinary Bland–Altman example. SciPy supplies the t quantile."""
from math import isclose, sqrt
from statistics import mean, stdev

from scipy.stats import t

x = [8, 10, 12, 15, 20]
y = [11, 9, 16, 17, 25]
differences = [test - reference for reference, test in zip(x, y)]
n = len(differences)
bias, sd = mean(differences), stdev(differences)
coverage = 1.96
alpha = 0.05
loa = [bias - coverage * sd, bias + coverage * sd]
critical = t.ppf(1 - alpha / 2, n - 1)
point_se = [sd / sqrt(n), sd * sqrt(1 / n + coverage**2 / (2 * (n - 1)))]
bias_ci = [bias - critical * point_se[0], bias + critical * point_se[0]]
limits_ci = [(value - critical * point_se[1], value + critical * point_se[1])
             for value in loa]

assert isclose(bias, 2.6, rel_tol=1e-12)
assert isclose(loa[0], -1.912258857822764, rel_tol=1e-12)
assert isclose(loa[1], 7.112258857822764, rel_tol=1e-12)
assert isclose(bias_ci[0], -0.2585251909870232, abs_tol=2e-10)
print(f"Bias {bias:.10f}, SD {sd:.10f}, limits [{loa[0]:.10f}, {loa[1]:.10f}]")
print(f"Bias CI {bias_ci}; limits CIs {limits_ci}")
print("Plot points:", [((a + b) / 2, b - a) for a, b in zip(x, y)])


def repeated_bias_interval(blocks):
    count = len(blocks)
    observations = [value for block in blocks for value in block]
    bias = mean(observations)
    score = [sum(block) - len(block) * bias for block in blocks]
    se = sqrt(count / (count - 1) * sum(value * value for value in score)) / len(observations)
    half_width = t.ppf(1 - alpha / 2, count - 1) * se
    return bias, se, (bias - half_width, bias + half_width)


balanced = repeated_bias_interval([[-1, 1], [9, 11], [19, 21]])
unequal = repeated_bias_interval([[2, 6, 8], [1, 1, 1], [4, 5], [16]])
assert isclose(balanced[1], 5.773502691896258, rel_tol=1e-12)
assert isclose(unequal[0], 44 / 9, rel_tol=1e-12)
assert isclose(unequal[1], 2.0765221687791553, rel_tol=1e-12)
print("Balanced and unequal repeated analytical bias (estimate, SE, interval)", balanced, unequal)
print("Repeated analytical intervals for the within-subject limits are unavailable")
