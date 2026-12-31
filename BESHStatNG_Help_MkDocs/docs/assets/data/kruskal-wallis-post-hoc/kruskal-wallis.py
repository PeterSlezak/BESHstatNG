"""Independent Kruskal–Wallis and all-pairs reference using NumPy and SciPy."""
import argparse
import csv
from itertools import combinations
import math
from pathlib import Path
import sys
import warnings

import numpy as np
import scipy
from scipy import integrate, special, stats


def read_groups(path, long):
    with open(path, newline="", encoding="utf-8-sig") as source:
        rows = csv.DictReader(source)
        if long:
            groups = {}
            for row in rows:
                if row["Group"] and row["Value"]:
                    groups.setdefault(row["Group"], []).append(float(row["Value"]))
        else:
            groups = {name: [] for name in rows.fieldnames}
            for row in rows:
                for name, group in groups.items():
                    if row[name]:
                        group.append(float(row[name]))
    if len(groups) < 2 or any(not group for group in groups.values()):
        raise ValueError("Provide at least two groups with observations.")
    if any(not np.isfinite(group).all() for group in groups.values()):
        raise ValueError("Supply finite observations and leave absent values blank.")
    return {name: np.asarray(group, dtype=float) for name, group in groups.items()}


def tie_sum(values):
    counts = np.unique(values, return_counts=True)[1].astype(float)
    return np.sum(counts**3 - counts)


def adjustments(raw):
    p = np.asarray(raw)
    order = np.argsort(p, kind="stable")
    factors = np.arange(len(p), 0, -1)
    holm = np.empty_like(p)
    holm[order] = np.minimum(1, np.maximum.accumulate(factors * p[order]))
    return holm, np.minimum(1, len(p) * p)


def normal_range_tail(q, k):
    """Integrate an upper tail conditional on the minimum of k normals."""
    if q == 0:
        return 1.0

    def minimum_density_times_tail(x):
        log_survival = special.log_ndtr(-x)
        log_ratio = special.log_ndtr(-(x + q)) - log_survival
        ratio = math.exp(log_ratio)
        conditional = 1.0 if ratio == 1 else -math.expm1((k - 1) * math.log1p(-ratio))
        return k * stats.norm.pdf(x) * math.exp((k - 1) * log_survival) * conditional

    # Split near the center of the large-q integrand so tiny positive tails
    # are resolved without subtracting from a probability rounded to one.
    split = -q / 2
    quadrature = dict(epsabs=1e-300, epsrel=3e-12)
    left = integrate.quad(minimum_density_times_tail, -np.inf, split, **quadrature)[0]
    right = integrate.quad(minimum_density_times_tail, split, np.inf, **quadrature)[0]
    return left + right


def analyze(groups, alpha):
    labels = list(groups)
    values = np.concatenate(list(groups.values()))
    sizes = np.array([len(group) for group in groups.values()])
    count = len(values)
    k = len(labels)
    ranks = stats.rankdata(values, method="average")
    rank_groups = np.split(ranks, np.cumsum(sizes)[:-1])
    means = np.array([group.mean() for group in rank_groups])
    h = 12 * np.sum(sizes * (means - (count + 1) / 2)**2) / (count * (count + 1))
    correction = 1 - tie_sum(values) / (count**3 - count)
    corrected_h = h / correction if correction > 0 else None
    corrected_p = stats.chi2.sf(corrected_h, k - 1) if corrected_h is not None else None
    if corrected_h is not None:
        omnibus = stats.kruskal(*groups.values())
        np.testing.assert_allclose([omnibus.statistic, omnibus.pvalue], [corrected_h, corrected_p],
                                   rtol=0, atol=1e-11)
    variance = np.var(ranks, ddof=1)
    df = count - k
    residual = sum(np.sum((group - mean)**2) for group, mean in zip(rank_groups, means))
    mse = residual / df if df > 0 else None
    if mse is not None and corrected_h is not None:
        np.testing.assert_allclose(mse, variance * (count - 1 - corrected_h) / df,
                                   rtol=1e-11, atol=1e-11)
    gate = k >= 3 and corrected_p is not None and corrected_p <= alpha and df > 0 and mse > 0
    summary = dict(N=count, k=k, H=h, C=correction, Hc=corrected_h,
                   p=stats.chi2.sf(h, k - 1), pc=corrected_p, pooled_variance=variance,
                   residual_df=df, residual_mse=mse, conover_available=gate)

    rows = []
    for i, j in combinations(range(k), 2):
        a, b = labels[i], labels[j]
        x, y = groups[a], groups[b]
        nx, ny = len(x), len(y)
        delta = means[i] - means[j]
        weight = 1 / nx + 1 / ny
        dunn_se = math.sqrt(variance * weight) if variance > 0 else None
        dunn_z = delta / dunn_se if dunn_se is not None else None
        conover_se = math.sqrt(mse * weight) if gate else None
        conover_t = delta / conover_se if gate else None
        row = dict(group_a=a, group_b=b, n_a=nx, n_b=ny, pooled_difference=delta,
                   dunn_se=dunn_se, dunn_z=dunn_z,
                   dunn_raw=2 * stats.norm.sf(abs(dunn_z)) if dunn_z is not None else None,
                   conover_se=conover_se, conover_t=conover_t, conover_df=df if gate else None,
                   conover_raw=2 * stats.t.sf(abs(conover_t), df) if gate else None,
                   dscf_difference=None, dscf_z=None, dscf_q=None, dscf_p=None,
                   dscf_scipy=None)
        if k >= 3:
            pair = np.concatenate([x, y])
            pair_ranks = stats.rankdata(pair, method="average")
            pair_diff = pair_ranks[:nx].mean() - pair_ranks[nx:].mean()
            ranked_u = pair_ranks[:nx].sum() - nx * (nx + 1) / 2
            # Verify U independently by comparing every cross-group observation.
            pair_u = sum(1 if lhs > rhs else 0.5 if lhs == rhs else 0 for lhs in x for rhs in y)
            if pair_u != ranked_u:
                raise ArithmeticError(f"U count disagrees with ranks for {a}, {b}.")
            total = len(pair)
            pair_variance = nx * ny * (total + 1 - tie_sum(pair) / (total * (total - 1))) / 12
            row["dscf_difference"] = pair_diff
            if pair_variance > 0:
                z = (pair_u - nx * ny / 2) / math.sqrt(pair_variance)
                q = math.sqrt(2) * abs(z)
                tail = normal_range_tail(q, k)
                scipy_tail = stats.studentized_range.sf(q, k, np.inf)
                if abs(tail - scipy_tail) > 1e-8:
                    warnings.warn(f"{a}, {b}: range tail {tail:.17g}, SciPy {scipy_tail:.17g}")
                row.update(dscf_z=z, dscf_q=q, dscf_p=tail, dscf_scipy=scipy_tail)
        rows.append(row)

    for method in ("dunn", "conover"):
        raw = [row[f"{method}_raw"] for row in rows]
        if all(p is not None for p in raw):
            holm, bonferroni = adjustments(raw)
        else:
            holm = bonferroni = [None] * len(raw)
        for row, h_p, b_p in zip(rows, holm, bonferroni):
            row[f"{method}_holm"] = h_p
            row[f"{method}_bonferroni"] = b_p
    for row in rows:
        for probability in ("dunn_holm", "dunn_bonferroni", "conover_holm",
                            "conover_bonferroni", "dscf_p"):
            p = row[probability]
            row[f"{probability}_decision"] = (
                "Unavailable" if p is None else "Significant" if p <= alpha else "Not significant"
            )
    return summary, rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="Wide CSV with one header per group.")
    parser.add_argument("--long", action="store_true", help="Read Group,Value columns.")
    parser.add_argument("--alpha", type=float, default=0.05)
    args = parser.parse_args()
    if not 0 < args.alpha < 1:
        parser.error("alpha must be between zero and one")
    summary, rows = analyze(read_groups(args.input, args.long), args.alpha)
    print(f"Python {sys.version.split()[0]}, NumPy {np.__version__}, SciPy {scipy.__version__}",
          file=sys.stderr)
    print(summary, file=sys.stderr)
    writer = csv.DictWriter(sys.stdout, fieldnames=rows[0], lineterminator="\n")
    writer.writeheader()
    writer.writerows(rows)


if __name__ == "__main__":
    main()
