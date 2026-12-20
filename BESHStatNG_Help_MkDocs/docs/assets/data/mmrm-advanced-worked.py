"""Work the two-arm, two-visit MMRM control from its balanced observations."""

import math
import sys

import numpy as np
from scipy.stats import t


observations = np.array([[[1, 2], [2, 5], [4, 5], [5, 8]],
                         [[2, 5], [3, 8], [5, 8], [6, 11]]], dtype=float)


def emit(label, **fields):
    print(label, *(f"{name}=" + ",".join(f"{value:.12g}" for value in values)
                   for name, values in fields.items()))


def contrast(label, weights, divisor):
    mean_covariance = np.kron(np.eye(2), cross_products / divisor / subjects_per_arm)
    estimate = weights @ means.ravel()
    variance = weights @ mean_covariance @ weights
    se = math.sqrt(variance)
    statistic = estimate / se
    margin = t.ppf(.975, residual_df) * se
    emit(label, estimate=[estimate], variance=[variance], se=[se], statistic=[statistic],
         df=[residual_df], p=[2 * t.sf(abs(statistic), residual_df)],
         interval=[estimate - margin, estimate + margin])


def adjust(label, raw):
    count = len(raw)
    order = np.argsort(raw, kind="stable")
    holm = np.empty(count)
    holm[order] = np.minimum(1, np.maximum.accumulate(raw[order] * np.arange(count, 0, -1)))
    sidak = [1 if p == 1 else -math.expm1(count * math.log1p(-p)) for p in raw]
    emit(label, raw=raw, bonferroni=np.minimum(1, count * raw), holm=holm, sidak=sidak)


if "--tsv" in sys.argv:
    print("ID\tArm\tVisit\tY")
    for arm, group in zip(("Control", "Active"), observations):
        for i, subject in enumerate(group, start=1):
            for visit, value in enumerate(subject):
                print(f"{arm[0]}{i}\t{arm}\t{visit}\t{value:g}")
    sys.exit(0)

subjects_per_arm = observations.shape[1]
means = observations.mean(axis=1)
residuals = (observations - means[:, None, :]).reshape(-1, 2)
cross_products = residuals.T @ residuals
reml_divisor = 2 * (subjects_per_arm - 1)
residual_df = observations.size - means.size
emit("fit", means=means.ravel(), cross_products=cross_products.ravel(),
     reml_covariance=(cross_products / reml_divisor).ravel(),
     ml_covariance=(cross_products / (2 * subjects_per_arm)).ravel())
for name, weights in {
    "baseline_difference": [-1, 0, 1, 0], "follow_up_difference": [0, -1, 0, 1],
    "control_change": [-1, 1, 0, 0], "active_change": [0, 0, -1, 1],
    "difference_in_change": [1, -1, -1, 1], "reversed_difference_in_change": [-1, 1, 1, -1],
}.items():
    contrast(name, np.array(weights), reml_divisor)
contrast("ml_difference_in_change", np.array([1, -1, -1, 1]), 2 * subjects_per_arm)
adjust("four_p_values", np.array([.040, .010, .030, .002]))
adjust("fitted_visit_family", 2 * t.sf(np.array([1, 3]) /
       np.sqrt(np.diag(cross_products) / reml_divisor * 2 / subjects_per_arm), residual_df))
