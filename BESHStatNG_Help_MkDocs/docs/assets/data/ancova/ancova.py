"""Independent QR reference, using cell indicators and explicit hypotheses."""
import json
import platform
import numpy as np
import scipy
from scipy import linalg, stats
import csv
from pathlib import Path

directory = Path(__file__).resolve().parent
with (directory / "treatment-site.csv").open(newline="") as source:
    CONTROL = [(r["Treatment"], r["Site"], float(r["X"]), float(r["Y"])) for r in csv.DictReader(source)]
with (directory / "varying-slopes.csv").open(newline="") as source:
    CONTROL2 = [(r["Group"], "", float(r["X"]), float(r["Y"])) for r in csv.DictReader(source)]


def fit(design, y):
    q, r = linalg.qr(design, mode="economic")
    beta = linalg.solve_triangular(r, q.T @ y)
    inverse = linalg.solve_triangular(r, np.eye(r.shape[0]))
    residual = y - design @ beta
    return beta, inverse @ inverse.T, residual @ residual


def check(rows, crossed, heterogeneous=False):
    x = np.array([row[2] for row in rows], dtype=float)
    z = x - x.mean()
    y = np.array([row[-1] for row in rows])
    groups = list(dict.fromkeys((a, b if crossed else "") for a, b, _, _ in rows))
    cell = np.array([[g == (a, b if crossed else "") for g in groups] for a, b, _, _ in rows])
    common = np.column_stack((cell, z))
    varying = np.column_stack((cell, cell * z[:, None]))
    _, _, s0 = fit(common, y)
    _, _, s1 = fit(varying, y)
    p0, p1 = common.shape[1], varying.shape[1]
    q, df1 = p1 - p0, len(y) - p1
    slope_f = ((s0 - s1) / q) / (s1 / df1)
    design = varying if heterogeneous else common
    beta, g, sse = fit(design, y)
    df = len(y) - design.shape[1]
    mse = sse / df
    levels = list(dict.fromkeys(a for a, _, _, _ in rows))
    margin = np.zeros((len(levels), len(beta)))
    for i, a in enumerate(levels):
        indices = [j for j, (level, _) in enumerate(groups) if level == a]
        margin[i, indices] = 1 / len(indices)
    l = margin[1:] - margin[0]
    test = l @ beta
    ss = test @ linalg.solve(l @ g @ l.T, test, assume_a="pos")
    f = ss / len(l) / mse
    pairs = [(j, i) for i in range(len(levels)) for j in range(i + 1, len(levels))]
    contrasts = np.array([margin[j] - margin[i] for j, i in pairs])
    differences = contrasts @ beta
    se = np.sqrt(np.einsum("ij,jk,ik->i", contrasts, g, contrasts) * mse)
    raw = 2 * stats.t.sf(abs(differences / se), df)
    order = raw.argsort()
    adjusted = np.empty_like(raw)
    adjusted[order] = np.minimum(1, np.maximum.accumulate(raw[order] * np.arange(len(raw), 0, -1)))
    output = dict(reference=x.mean(), df=df, rank=design.shape[1], sse=sse, mse=mse, beta=beta,
                  slope_f=slope_f, slope_df=[q, df1], slope_p=stats.f.sf(slope_f, q, df1),
                  means=margin @ beta, ss_a=ss, f_a=f, p_a=stats.f.sf(f, len(l), df),
                  eta_a=ss/(ss+sse), differences=differences, se=se, p=raw, holm=adjusted)
    if crossed:
        for key, rows_l in {
            "site": [[-0.3333333333333333, 0.3333333333333333] * 3 + [0]],
            "interaction": [[1, -1, -1, 1, 0, 0, 0], [1, -1, 0, 0, -1, 1, 0]],
            "simple_L": [[1, 0, -1, 0, 0, 0, 0], [1, 0, 0, 0, -1, 0, 0]],
        }.items():
            h = np.array(rows_l)
            delta = h @ beta
            test_f = delta @ linalg.solve(h @ g @ h.T, delta, assume_a="pos") / len(h) / mse
            output[key] = [test_f, stats.f.sf(test_f, len(h), df)]
    if heterogeneous:
        h = np.array([[-1, 1, 0, 0], [0, 0, -1, 1]])
        d0, d1 = h @ beta
        s = h @ g @ h.T * mse
        t2 = stats.t.isf(0.025, df) ** 2
        output["jn"] = np.sort(np.roots([d1*d1-t2*s[1, 1], 2*(d0*d1-t2*s[0, 1]), d0*d0-t2*s[0, 0]])) + x.mean()
    return output


if __name__ == "__main__":
    print(json.dumps(dict(python=platform.python_version(), numpy=np.__version__, scipy=scipy.__version__,
                          one=check(CONTROL, False), two=check(CONTROL, True),
                          varied=check(CONTROL2, False, True),
                          shifted=check([(a, b, x+100, y) for a,b,x,y in CONTROL2], False, True)),
                     indent=2, default=lambda v: v.tolist()))
