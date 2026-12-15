"""Reproduce the two blocked analyses at alpha .05, using NumPy and SciPy."""

import csv
from itertools import combinations
from math import comb, sqrt
from pathlib import Path

import numpy as np
from scipy import stats
from scipy.linalg import helmert

ALPHA = .05
LABELS = ("Baseline", "Week 4", "Week 8")


def load_cases():
    cases = {}
    with Path(__file__).with_name("worked-blocks.csv").open(newline="", encoding="utf-8") as source:
        for row in csv.DictReader(source):
            admitted, excluded = cases.setdefault(row["scenario"], ([], []))
            labels = LABELS[:2] if row["scenario"] == "two-treatments" else LABELS
            if any(not row[label] for label in labels):
                excluded.append(row["subject"])
            else:
                admitted.append((row["subject"], [float(row[label]) for label in labels]))
    return cases


def pairs(values, error_ms):
    subjects, visits = values.shape
    print("RM pair, method, difference, df, q, upper-tail p, interval")
    for first, second in combinations(range(visits), 2):
        diff = values[:, first] - values[:, second]
        for method, df, se in [
            ("paired variance", subjects - 1, diff.std(ddof=1) / sqrt(2 * subjects)),
            ("pooled variance", (subjects - 1) * (visits - 1), sqrt(error_ms / subjects)),
        ]:
            if not np.isfinite(se) or se <= 0:
                print(LABELS[first], LABELS[second], method, diff.mean(), df, "inference unavailable")
                continue
            q = abs(diff.mean()) / se
            probability = stats.studentized_range.sf(q, visits, df)
            half_width = stats.studentized_range.ppf(1 - ALPHA, visits, df) * se
            print(LABELS[first], LABELS[second], method, diff.mean(), df, q, probability,
                  float(diff.mean() - half_width), float(diff.mean() + half_width))


def repeated_anova(values, include_pairs):
    subjects, visits = values.shape
    grand_mean = values.mean()
    visit_means = values.mean(axis=0)
    subject_means = values.mean(axis=1, keepdims=True)
    contrasts = values - values[:, :1]
    centered = contrasts - contrasts.mean(axis=0)
    residuals = centered - centered.mean(axis=1, keepdims=True)
    condition_ss = subjects * sum((visit_means - grand_mean) ** 2)
    subject_ss = visits * sum((subject_means[:, 0] - grand_mean) ** 2)
    error_ss = (residuals ** 2).sum()
    total_ss = ((values - grand_mean) ** 2).sum()
    q, error_df = visits - 1, (subjects - 1) * (visits - 1)
    assert np.isclose(total_ss, condition_ss + subject_ss + error_ss)
    print("RM condition/subject/error/total SS:", condition_ss, subject_ss, error_ss, total_ss)
    print("RM condition/subject/error/total df:", q, subjects - 1, error_df, subjects * visits - 1)
    if subjects < 2:
        print("RM: fewer than two complete subjects, inference unavailable")
        return
    if error_ss == 0:
        print("RM: no estimable residual variance")
        return
    error_ms = error_ss / error_df
    f_statistic = condition_ss / q / error_ms
    print("RM F, upper-tail p:", f_statistic, stats.f.sf(f_statistic, q, error_df))
    contrasts = values @ helmert(visits).T
    covariance = np.atleast_2d(np.cov(contrasts, rowvar=False))
    trace = covariance.trace()
    gg = trace ** 2 / (q * (covariance ** 2).sum())
    hf_denominator = q * (subjects - 1 - q * gg)
    hf_raw = (subjects * q * gg - 2) / hf_denominator if hf_denominator else np.nan
    if visits == 2:
        print("Mauchly: inapplicable because sphericity is automatic with two treatments")
        gg = hf = 1.0
    else:
        hf = min(1, hf_raw) if np.isfinite(hf_raw) and hf_raw > 0 else np.nan
    print("RM GG epsilon, df, upper-tail p:", gg, (float(q * gg), float(error_df * gg)),
          stats.f.sf(f_statistic, q * gg, error_df * gg))
    print("RM HF raw and applied epsilon, reference df and upper-tail p:", hf_raw, hf,
          (float(q * hf), float(error_df * hf)), stats.f.sf(f_statistic, q * hf, error_df * hf))
    if visits == 3 and subjects > q and np.linalg.matrix_rank(covariance) == q:
        w = np.linalg.det(covariance) / (trace / q) ** q
        scale = subjects - 1 - (2 * q ** 2 + q + 2) / (6 * q)
        statistic = -scale * np.log(w)
        # This example has q=2, for which the second-order term is zero.
        print("Mauchly W, chi-square, upper-tail p:", w, statistic, stats.chi2.sf(statistic, 2))
    if include_pairs:
        pairs(values, error_ms)


def friedman(values, include_pairs):
    blocks, treatments = values.shape
    ranks = np.array([stats.rankdata(row, method="average") for row in values])
    sums = ranks.sum(axis=0)
    means = sums / blocks
    center = (treatments + 1) / 2
    tie_numerator = sum(count ** 3 - count for row in values for count in np.unique(row, return_counts=True)[1])
    correction = 1 - tie_numerator / (blocks * (treatments ** 3 - treatments))
    print("Friedman sum and mean ranks:", sums.tolist(), means.tolist())
    if blocks < 2:
        print("Friedman: fewer than two complete blocks, inference unavailable")
        return
    if correction == 0:
        print("Friedman: all blocks tied, no omnibus inference")
        return
    q = 12 * ((sums - blocks * center) ** 2).sum() / (blocks * treatments * (treatments + 1) * correction)
    dfn, dfd = treatments - 1, (blocks - 1) * (treatments - 1)
    chi_tail = stats.chi2.sf(q, dfn)
    np.testing.assert_allclose([q, chi_tail], stats.friedmanchisquare(*values.T), rtol=1e-12)
    print("Friedman tie correction, Q, df, upper-tail p:", correction, q, dfn, chi_tail)
    if np.all(ranks == ranks[0]):
        print("Friedman F: concordant ranks, mathematical limit F=Inf, p=0")
    else:
        f_statistic = (blocks - 1) * q / (blocks * dfn - q)
        print("Friedman F, df, upper-tail p:", f_statistic, (dfn, dfd), stats.f.sf(f_statistic, dfn, dfd))
    if include_pairs:
        conover_scale = sqrt(2 * blocks * ((ranks - means) ** 2).sum() / dfd)
        dunn_scale = sqrt(blocks * treatments * (treatments + 1) / 6)
        nemenyi_scale = sqrt(treatments * (treatments + 1) / (12 * blocks))
        cd = stats.studentized_range.ppf(1 - ALPHA, treatments, np.inf) * nemenyi_scale
        print("Nemenyi critical difference:", cd)
        print("Friedman pair, rank sum difference, Conover p, Dunn adjusted p, Nemenyi adjusted p")
        for first, second in combinations(range(treatments), 2):
            diff = sums[first] - sums[second]
            conover_p = 2 * stats.t.sf(abs(diff) / conover_scale, dfd) if conover_scale > 0 else "unavailable"
            dunn_p = min(1, comb(treatments, 2) * 2 * stats.norm.sf(abs(diff) / dunn_scale))
            nemenyi_p = stats.studentized_range.sf(abs(diff / blocks) / nemenyi_scale, treatments, np.inf)
            print(LABELS[first], LABELS[second], diff, conover_p, dunn_p, nemenyi_p)


if __name__ == "__main__":
    for name, (admitted, excluded) in load_cases().items():
        print(f"\n{name}: admitted {[subject for subject, _ in admitted]}, excluded {excluded}")
        values = np.array([row for _, row in admitted])
        if name in {"visits", "spherical", "additive", "rm-tail", "two-treatments", "mixed-tukey", "one-after-deletion"}:
            repeated_anova(values, include_pairs=name in {"visits", "mixed-tukey"})
        if name in {"visits", "friedman-f", "concordant", "all-tied", "friedman-tail", "friedman-tail-swap", "one-after-deletion"}:
            friedman(values, include_pairs=name in {"visits", "friedman-tail", "friedman-tail-swap"})
