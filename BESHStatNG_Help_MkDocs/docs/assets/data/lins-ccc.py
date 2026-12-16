#!/usr/bin/env python3
"""Reproduce the sample-moment Lin concordance worked example."""
from math import atanh, erfc, sqrt, tanh
from statistics import NormalDist, covariance, mean, variance

reference = [3, 5, 8, 9, 13, 16]
test = [4, 4, 9, 12, 10, 19]
alpha = 0.05
null = 0.0

n = len(reference)
vx = variance(reference)
vy = variance(test)
cross = covariance(reference, test)
mean_difference = mean(reference) - mean(test)
concordance = 2 * cross / (vx + vy + mean_difference**2)
pearson = cross / sqrt(vx * vy)
bias_correction = 2 * sqrt(vx * vy) / (vx + vy + mean_difference**2)
location = mean_difference / (vx * vy)**0.25
scale = sqrt(vx / vy)

fisher = atanh(concordance)
se_z = 1 / sqrt(n - 3)
margin = NormalDist().inv_cdf(1 - alpha / 2) * se_z
z = (fisher - atanh(null)) / se_z
results = {
    "pairs": n,
    "ccc": concordance,
    "pearson": pearson,
    "bias_correction": bias_correction,
    "location": location,
    "scale": scale,
    "ci_lower": tanh(fisher - margin),
    "ci_upper": tanh(fisher + margin),
    "z": z,
    "two_sided_p": erfc(abs(z) / sqrt(2)),
    "plot_min": min(reference + test),
    "plot_max": max(reference + test),
}
for key, value in results.items():
    print(f"{key}={value:.17g}")
