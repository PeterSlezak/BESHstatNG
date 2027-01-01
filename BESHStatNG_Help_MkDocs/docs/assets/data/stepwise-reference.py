"""Enumerate legal one-effect moves on the two downloadable control datasets."""
import csv
from pathlib import Path

import numpy as np
from scipy.special import expit
from scipy.optimize import minimize
from scipy.stats import f

TERMS = ("A", "B", "C", "D")


def data(name):
    with (Path(__file__).parent / name).open(newline="", encoding="utf-8-sig") as file:
        return np.array([[float(row[key]) for key in (*TERMS, "Y")] for row in csv.DictReader(file)])


def fit(values, terms, binary):
    design = np.column_stack([np.ones(len(values)), values[:, [TERMS.index(t) for t in terms]]])
    y = values[:, -1]
    if binary:
        def loss(beta):
            eta = design @ beta
            return np.logaddexp(0.0, (1 - 2 * y) * eta).sum()

        def gradient(beta):
            return design.T @ (expit(design @ beta) - y)

        result = minimize(loss, np.zeros(design.shape[1]), jac=gradient, method="BFGS", tol=1e-10)
        if np.max(np.abs(gradient(result.x))) > 1e-6:
            raise RuntimeError(result.message)
        return -loss(result.x), len(result.x), np.nan, result.x

    beta, _, rank, _ = np.linalg.lstsq(design, y, rcond=None)
    rss = np.linalg.norm(y - design @ beta) ** 2
    ll = -len(y) / 2 * (np.log(2 * np.pi * rss / len(y)) + 1)
    return ll, rank + 1, rss, beta


def path(values, binary, direction, criterion):
    current = () if direction == "forward" else TERMS
    n = len(values)

    def evaluate(terms):
        ll, k, rss, beta = fit(values, terms, binary)
        score = -2 * ll + (np.log(n) if criterion == "BIC" else 2) * k
        if criterion == "AICc":
            score += 2 * k * (k + 1) / (n - k - 1)
        return score, rss, beta

    initial, rss, beta = evaluate(current)
    print(direction, criterion, "start", current, initial, rss, beta)
    while True:
        legal = []
        for term in TERMS:
            if term in current and direction != "forward":
                candidate = tuple(t for t in current if t != term)
            elif term not in current and direction != "backward":
                candidate = tuple(t for t in TERMS if t in current or t == term)
            else:
                continue
            legal.append((evaluate(candidate), candidate))
        if not legal:
            break
        best, candidate = min(legal, key=lambda neighbor: neighbor[0][0])
        if initial - best[0] <= 1e-8:
            break
        current, initial = candidate, best[0]
        print("  accepted", candidate, *best)


if __name__ == "__main__":
    linear = data("stepwise-linear.csv")
    binary = data("stepwise-binomial.csv")
    for kind, values in ((False, linear), (True, binary)):
        for mode in ("forward", "backward", "both"):
            for name in (("AIC", "BIC") if kind else ("AIC", "BIC", "AICc")):
                path(values, kind, mode, name)
    rss0 = fit(linear, ("A", "B"), False)[2]
    rss1 = fit(linear, ("A", "B", "C"), False)[2]
    statistic = (rss0 - rss1) / (rss1 / 12)
    print("Add C partial F", statistic, f.sf(statistic, 1, 12))
