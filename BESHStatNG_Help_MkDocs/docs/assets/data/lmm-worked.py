"""Run with Python, NumPy and SciPy. Add --tsv to print the treatment worksheet."""
import csv
import sys

import numpy as np
from scipy.linalg import cho_factor, cho_solve
from scipy.optimize import minimize_scalar


TREATMENTS = ("control", "G1_2uM", "G1_10uM", "G2_2uM", "G2_10uM")
HAND = [(g, t, y) for g, pairs in enumerate(((1, 2), (2, 5), (4, 5), (5, 8)), 1)
        for t, y in enumerate(pairs)]


def treatment_rows():
    rows = []
    for j in range(30):
        for t in (0, 1, 3, 4)[:1 if j == 29 else 2 + j % 3]:
            male = (j // 2) % 2
            hct = 34 + ((11*j + 7*t) % 29) / 2
            group = j % len(TREATMENTS)
            subject_shift = ((13*j) % 17 - 8) * .22
            error = ((13*j + 11*t + 3*j*t) % 19 - 9) * .12
            y = 11 + 1.15*male + .19*hct + (0, -.38, .68, 1.27, .33)[group] + subject_shift + error
            rows.append((f"P{j+1:02d}", t, round(y, 10), male, hct, TREATMENTS[group]))
    rows[9] = (*rows[9][:4], "", rows[9][5])
    rows[31] = ("", *rows[31][1:])
    rows.insert(15, ("P04", 1, "#N/A", 1, 38.5, "G2_2uM"))
    return sorted(rows, key=lambda row: (row[1], row[0]), reverse=True)


def fit(y, x, ids, reml):
    y, x, ids = np.asarray(y), np.asarray(x), np.asarray(ids)
    groups = [ids == subject for subject in np.unique(ids)]
    p = x.shape[1]
    df_scale = len(y) - p if reml else len(y)

    def evaluate(ratio):
        xwx, xwy, logdet = np.zeros((p, p)), np.zeros(p), 0.
        block_factors = []
        for mask in groups:
            n = int(mask.sum())
            factor = cho_factor(np.eye(n) + ratio * np.ones((n, n)))
            block_factors.append(factor)
            xwx += x[mask].T @ cho_solve(factor, x[mask])
            xwy += x[mask].T @ cho_solve(factor, y[mask])
            logdet += np.log1p(n * ratio)
        beta = np.linalg.solve(xwx, xwy)
        resid = y - x @ beta
        weighted_resid = [cho_solve(factor, resid[mask]) for mask, factor in zip(groups, block_factors)]
        s2 = sum(resid[mask] @ r for mask, r in zip(groups, weighted_resid)) / df_scale
        criterion = df_scale * (np.log(2 * np.pi * s2) + 1) + logdet
        if reml:
            criterion += np.linalg.slogdet(xwx)[1]
        return dict(beta=beta, sigma2=s2, tau2=ratio*s2,
                    loglik=-criterion/2, vcov=s2*np.linalg.inv(xwx),
                    blup=np.array([ratio * r.sum() for r in weighted_resid]))

    optimum = minimize_scalar(lambda log_ratio: -evaluate(np.exp(log_ratio))["loglik"],
                              bounds=(-18, 18), method="bounded", options={"xatol": 1e-10})
    return max((evaluate(0), evaluate(np.exp(optimum.x))), key=lambda values: values["loglik"])


def show(label, results):
    fmt = lambda values: ",".join(format(value, ".10g") for value in values)
    print(f"{label} beta={fmt(results['beta'])} sigma2={results['sigma2']:.10g} "
          f"tau2={results['tau2']:.10g} loglik={results['loglik']:.10g} "
          f"se={fmt(np.sqrt(np.diag(results['vcov'])))}")


if __name__ == "__main__":
    rows = treatment_rows()
    if "--tsv" in sys.argv:
        writer = csv.writer(sys.stdout, delimiter="\t", lineterminator="\n")
        writer.writerow(("ID", "Visit", "Response_num", "Male_binary", "Hematocrit_num", "Treatment"))
        writer.writerows(rows)
        sys.exit(0)

    y_hand = [y for _, _, y in HAND]
    x_hand = [(1, t) for _, t, _ in HAND]
    groups_hand = [g for g, _, _ in HAND]
    retained = [row for row in rows if row[0] and row[2] != "#N/A" and row[4] != ""]
    design = [(1, male, hct, *(int(trt == level) for level in TREATMENTS[1:]))
              for _, _, _, male, hct, trt in retained]
    for method in ("ML", "REML"):
        hand = fit(y_hand, x_hand, groups_hand, method == "REML")
        assert np.allclose(hand["beta"], [3, 2])
        assert np.isclose(hand["sigma2"], .5 if method == "ML" else 2/3)
        assert np.isclose(hand["tau2"], 3 if method == "ML" else 4)
        if method == "REML":
            assert np.allclose(hand["blup"], np.array([-30, -6, 6, 30]) / 13)
        show("hand-" + method, hand)
        show("treatment-" + method, fit([r[2] for r in retained], design, [r[0] for r in retained], method == "REML"))
