"""Direct risk-set oracle. R fitted design is input, R statistics are comparison only."""
import csv
from pathlib import Path

import numpy as np
from scipy.optimize import minimize
from scipy.stats import chi2

ROOT = Path.cwd()
ATOL = {"transform": 2e-13, "chisq": 2e-10, "log_p": 2e-10, "block": 2e-13}
RTOL = {"transform": 2e-13, "chisq": 2e-10, "log_p": 2e-10, "block": 2e-13}


def read(path):
    with path.open(newline="") as stream:
        return list(csv.DictReader(stream))


def transform(time, event):
    result = {"identity": time, "log": np.full(len(time), np.nan),
              "rank": np.empty(len(time)), "km": np.empty(len(time))}
    np.log(time, out=result["log"], where=time > 0)
    survival = 1.
    seen = 0
    for t in np.unique(time):
        mask = time == t
        count = mask.sum()
        result["rank"][mask] = seen + (count + 1.) / 2.
        result["km"][mask] = 1. - survival
        survival *= 1. - np.sum(event & mask) / (len(time) - seen)
        seen += count
    return result


def blocks(time, event, strata, x, beta, ties):
    eta = x @ beta
    p = x.shape[1]
    result = []
    for group in dict.fromkeys(strata):
        in_group = strata == group
        for t in np.unique(time[in_group & event]):
            at_risk = in_group & (time >= t)
            fail = (time[at_risk] == t) & event[at_risk]
            risk_x, risk_eta = x[at_risk], eta[at_risk]
            eta_shift = risk_eta.max()
            w = np.exp(risk_eta - eta_shift)
            death_count = fail.sum()
            observed = risk_x[fail].sum(axis=0)
            score = observed.copy()
            info = np.zeros((p, p))
            means = []
            loglik = risk_eta[fail].sum()
            for step in range(death_count):
                effective = w * (1. - fail * (step / death_count if ties == "efron" else 0.))
                denom = effective.sum()
                mean = effective @ risk_x / denom
                means.append(mean)
                centered = risk_x - mean
                score -= mean
                info += (centered.T * effective) @ centered / denom
                loglik -= np.log(denom) + eta_shift
            result.append(dict(group=group, time=t, d=int(death_count), n=int(at_risk.sum()),
                u=score, info=info, means=np.array(means), ll=loglik))
    return result


def test(time, event, strata, x, beta, ties, terms):
    results = {}
    b = blocks(time, event, strata, x, beta, ties)
    transforms = transform(time, event)
    p = x.shape[1]
    a = sum(v["info"] for v in b)
    for name, g in transforms.items():
        if not np.isfinite(g[event]).all():
            continue
        centered = g - g[event].mean()
        lookup = dict(zip(time, centered))
        u = sum(lookup[v["time"]] * v["u"] for v in b)
        cross = sum(lookup[v["time"]] * v["info"] for v in b)
        c = sum(lookup[v["time"]] ** 2 * v["info"] for v in b)
        j = c - cross.T @ np.linalg.solve(a, cross)
        for label, ix in terms.items():
            subset = j[np.ix_(ix, ix)]
            rhs = u[ix]
            statistic = rhs @ np.linalg.solve(subset, rhs)
            cross_subset = cross[:, ix]
            augmented = np.block([[a, cross_subset], [cross_subset.T, c[np.ix_(ix, ix)]]])
            augmented_rhs = np.r_[np.zeros(p), rhs]
            reference = augmented_rhs @ np.linalg.solve(augmented, augmented_rhs)
            assert np.isclose(statistic, reference, rtol=2e-10, atol=2e-10), (name, label)
            results[name, label] = (float(statistic), len(ix), float(chi2.sf(statistic, len(ix))))
    return results, b, transforms



for file, names, ties in (("cox-ph-efron-data.csv", ["x1", "x2"], "efron"),
                          ("cox-ph-breslow-data.csv", ["x"], "breslow")):
    rows = read(ROOT / file)
    time = np.array([float(r["time"]) for r in rows])
    event = np.array([r["status"] == "1" for r in rows])
    strata = np.full(len(rows), "0")
    x = np.array([[float(r[name]) for name in names] for r in rows])
    beta = np.zeros(len(names))
    if ties == "efron":
        def objective(coef):
            fitted = blocks(time, event, strata, x, coef, ties)
            return -sum(b["ll"] for b in fitted), -sum(b["u"] for b in fitted)
        fit = minimize(objective, [0.1, -0.1], jac=True, method="BFGS", options={"gtol":1e-12})
        beta = fit.x
        print("Optimizer:", fit.message, "coefficients:", beta, "score:", -fit.jac)
    columns = {name:[i] for i,name in enumerate(names)}
    columns["GLOBAL"] = list(range(len(names)))
    result, info, transformed = test(time, event, strata, x, beta, ties, columns)
    print(file)
    for (transform_name, label), values in result.items():
        print(transform_name, label, *values)
    if ties == "breslow":
        print(info)
        print("Failure ranks:", transformed["rank"][event], "KM:", transformed["km"][event])
        np.testing.assert_allclose(list(result.values()), [[4, 1, .0455002638963584]]*8,
                                   atol=2e-13, rtol=0)
