"""Independent direct estimating-equation and Gray covariance ledger."""
import csv
import json
import sys
from pathlib import Path

import numpy as np
from scipy.optimize import root
from scipy.stats import chi2


def gray(time, status, group, target):
    levels, group = np.unique(group, return_inverse=True)
    membership = np.equal.outer(group, np.arange(len(levels)))
    k = len(levels)
    survival, cif, null_complement = np.ones(k), np.zeros(k), 1.0
    score, integral = np.zeros(k), np.zeros((k, k))
    increments, audit = [], []
    for t in np.unique(time):
        y = membership[time >= t].sum(axis=0)
        d = membership[(time == t) & (status == target)].sum(axis=0)
        c = membership[(time == t) & (status != 0) & (status != target)].sum(axis=0)
        if not (d+c).any():
            continue
        h = np.divide(y, survival, where=y > 0, out=np.zeros(k))
        total_h, risk = h.sum(), h * (1 - cif)
        pooled_jump = d.sum() / total_h
        if d.sum():
            score += d - d.sum() * risk / risk.sum()
        contrast = np.diag(h) - np.outer(h, h) / total_h
        if pooled_jump:
            integral += contrast * (pooled_jump / null_complement)
        null_complement -= pooled_jump
        cif += np.divide(survival * d, y, where=y > 0, out=np.zeros(k))
        after = survival - np.divide(survival * (d+c), y, where=y > 0, out=np.zeros(k))
        audit.append(dict(time=t, ordinary=y.tolist(), adjusted=risk.tolist(), target=d.tolist(), competitor=c.tolist()))
        for g in np.flatnonzero(y):
            ratio = null_complement / after[g] if after[g] > 0 else 0
            if d.sum():
                finite_ties = (total_h * survival[g] - d.sum()) / (total_h * survival[g] - 1) if d.sum() > 1 else 1
                a = 1 - ratio
                increments.append((g, contrast[:, g] - a * integral[:, g], a, finite_ties * pooled_jump / h[g]))
            if c[g] and after[g] > 0:
                finite_ties = (y[g] - c[g]) / (y[g] - 1) if c[g] > 1 else 1
                increments.append((g, -ratio * integral[:, g], ratio, finite_ties * c[g] / h[g]**2))
        survival = after
    covariance = np.zeros((k, k))
    for g, vector, influence, variance in increments:
        final = vector + influence * integral[:, g]
        covariance += variance * np.outer(final, final)
    if not np.linalg.matrix_rank(covariance[:-1, :-1]) == k - 1:
        return dict(audit=audit, scores=score.tolist(), covariance=covariance.tolist(), unavailable="singular")
    statistic = score[:-1] @ np.linalg.solve(covariance[:-1, :-1], score[:-1])
    return dict(levels=levels.tolist(), audit=audit, scores=score.tolist(), covariance=covariance.tolist(),
                statistic=statistic, df=k-1, p=chi2.sf(statistic, k-1))


def fine_gray(time, status, groups, x, target=1, beta=None, package_tail=False):
    blocks, censor_blocks = [], []
    censor_left = {name: {} for name in set(groups)}
    for name in censor_left:
        members, probability = groups == name, 1.0
        for t in np.unique(time):
            risk = (time >= t) & members
            censor = (time == t) & (status == 0) & members
            censor_left[name][t] = 0 if package_tail and t > time[members].max() else probability
            if censor.any():
                probability *= 1 - censor.sum() / risk.sum()
                censor_blocks.append((name, t, risk, censor))
    competitor = (status != 0) & (status != target)
    for t in np.unique(time[status == target]):
        events = (time == t) & (status == target)
        prior = (time < t) & competitor
        w = (time >= t).astype(float)
        w[prior] = [censor_left[g][t] / censor_left[g][j] for g, j in zip(groups[prior], time[prior])]
        blocks.append((t, events, w))

    def moments(b):
        subjects = np.zeros_like(x)
        bread = np.zeros((x.shape[1], x.shape[1]))
        censor_kernels = np.zeros((len(censor_blocks), x.shape[1]))
        e = np.exp(x @ b)
        for t, events, w in blocks:
            mass = w * e
            mass /= mass.sum()
            residual = x - mass @ x
            contribution = mass[:, None] * residual
            bread += events.sum() * (residual.T @ contribution)
            subjects += residual * events[:, None] - events.sum() * contribution
            for index, (g, u, _, _) in enumerate(censor_blocks):
                if u <= t:
                    prior = (groups == g) & competitor & (time < u)
                    censor_kernels[index] = censor_kernels[index] + (events & (groups == g)).sum() * contribution[prior].sum(axis=0)
        return subjects, bread, censor_kernels

    if beta is None:
        beta = root(lambda b: moments(b)[0].sum(axis=0), np.zeros(x.shape[1]), tol=1e-11).x
    subjects, bread, kernels = moments(beta)
    score = subjects.sum(axis=0)
    for (_, _, risk, censor), kernel in zip(censor_blocks, kernels):
        martingale = censor.astype(float) - risk * censor.sum() / risk.sum()
        subjects += np.outer(martingale / risk.sum(), kernel)
    solved = np.linalg.solve(bread, subjects.T)
    return dict(beta=beta.tolist(), bread=bread.tolist(), score=score.tolist(),
                influence=subjects.tolist(), covariance=(solved @ solved.T).tolist())


def run(directory):
    with (directory / "gray-tests.csv").open(newline="") as stream:
        cases = list(csv.DictReader(stream))
    with (directory / "crr-fresh.csv").open(newline="") as stream:
        package = {row["design"]: row for row in csv.DictReader(stream)}
    report = {}
    for design in sorted({c["design"] for c in cases}):
        data = np.genfromtxt(directory / f"{design}-input.csv", delimiter=",", names=True, dtype=None, encoding="utf-8")
        for case in [c for c in cases if c["design"] == design]:
            target = int(case["cause"])
            check = gray(data["time"], data["status"], data["group"], target)
            assert abs(check["statistic"] - float(case["stat"])) < 1e-12
            assert abs(check["p"] - float(case["pv"])) < 1e-12
            report[f"{design}-gray-{target}"] = check
        x = np.column_stack([data[name] for name in ("x", "z") if name in data.dtype.names]).astype(float)
        for grouped in (False, True):
            flag = str(grouped).upper()
            fit = package[f"{design}-{flag}-TRUE"]
            values = np.asarray([float(value) for value in fit["detail"].split()])
            p = x.shape[1]
            groups = data["group"] if grouped else np.zeros(len(x), dtype=int)
            result = fine_gray(data["time"], data["status"], groups, x, beta=values[:p])
            expected = values[2*p:].reshape((p, p), order="F")
            result["max_abs_package_delta"] = float(np.max(np.abs(expected - result["covariance"])))
            if result["max_abs_package_delta"] > 1e-12:
                tail = fine_gray(data["time"], data["status"], groups, x, beta=values[:p], package_tail=True)
                result["max_abs_with_package_tail"] = float(np.max(np.abs(expected - tail["covariance"])))
                result["score_with_package_tail"] = tail["score"]
            report[f"{design}-fg-{flag}"] = result
    (directory / "independent.json").write_text(json.dumps(report, indent=2, default=lambda value: value.item()) + "\n")
    return report


if __name__ == "__main__":
    result = run(Path(sys.argv[1]))
    print("Independent Gray cause tests:", sum("-gray-" in key for key in result))
    print("Matched crr covariance maximum:", max(value["max_abs_package_delta"] for value in result.values() if "beta" in value))
