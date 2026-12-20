"""Reproduce the two MMRM controls with the Python standard library."""

from math import fsum, log, pi, sqrt


identity = [(0, 1.1), (1, 2.9), (0, 0.8), (1, 3.2), (0, 1.1), (1, 2.9)]
at_zero, at_one = ([y for visit, y in identity if visit == v] for v in (0, 1))
intercept = fsum(at_zero) / len(at_zero)
next_mean = fsum(at_one) / len(at_one)
effect = next_mean - intercept
rss = fsum((y - (intercept + visit * effect)) ** 2 for visit, y in identity)
n = len(identity)
variance = rss / n
log_likelihood = -n / 2 * (1 + log(2 * pi * variance))
se_intercept = sqrt(variance / len(at_zero))
se_visit = sqrt(variance * (1 / len(at_zero) + 1 / len(at_one)))
print(f"A intercept={intercept:.12g} visit={effect:.12g} rss={rss:.12g} "
      f"variance_ml={variance:.12g} variance_reml={rss / (n - 2):.12g} "
      f"loglik_ml={log_likelihood:.12g} se_intercept={se_intercept:.12g} se_visit={se_visit:.12g}")

unstructured = [(1, 2), (2, 5), (4, 5), (5, 8)]
m = len(unstructured)
means = [fsum(row[i] for row in unstructured) / m for i in range(2)]
cross_products = [
    [fsum((row[i] - means[i]) * (row[j] - means[j]) for row in unstructured) for j in range(2)]
    for i in range(2)
]
change_variance = (cross_products[0][0] + cross_products[1][1] - 2 * cross_products[0][1]) / ((m - 1) * m)
print(f"B mean_visit_0={means[0]:.12g} mean_visit_1={means[1]:.12g} "
      f"change={means[1] - means[0]:.12g} variance_change_reml={change_variance:.12g}")
for i, row in enumerate(cross_products, start=1):
    for j, value in enumerate(row, start=1):
        print(f"B_cov_{i}_{j} reml={value / (m - 1):.12g} ml={value / m:.12g}")
