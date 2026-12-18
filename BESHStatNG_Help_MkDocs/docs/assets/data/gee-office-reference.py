"""Independent weighted Gaussian AR(1) GEE example. Requires NumPy and SciPy."""
import json
from math import cos, sin
from itertools import groupby

import numpy as np
from scipy.optimize import brentq


def observations():
    for group in range(12):
        for position, visit in enumerate((2, 5, 11)):
            if group % 7 == 0 and position == 1:
                continue
            x = .19 * group + .4 * position + .1 * ((group + 2 * position) % 4)
            offset = .03 * (group - 6) + .02 * position
            residual = .44 * sin(1.7 * group + 2.3 * position) + .4 * cos(.63 * group)
            yield dict(y=1.25 + .65 * x + offset + residual, x=x, subject=f'S{group:02}',
                       visit=visit, weight=.7 + .13 * ((2 * group + position) % 7), offset=offset)


def evaluate(clusters, rho):
    design = [np.column_stack((np.ones(len(g)), [r['x'] for r in g])) for g in clusters]
    weights = [np.array([r['weight'] for r in g]) for g in clusters]
    adjusted = [np.array([r['y'] - r['offset'] for r in g]) for g in clusters]
    working = [rho ** np.abs(np.subtract.outer(np.arange(len(g)), np.arange(len(g)))) for g in clusters]
    operators = [np.linalg.solve(r, x).T * w for x, r, w in zip(design, working, weights)]
    bread = sum(k @ x for k, x in zip(operators, design))
    beta = np.linalg.solve(bread, sum(k @ y for k, y in zip(operators, adjusted)))
    residuals = [y - x @ beta for y, x in zip(adjusted, design)]
    n = sum(map(len, clusters))
    pairs = n - len(clusters)
    scale = sum(np.dot(w, e * e) for w, e in zip(weights, residuals)) / (sum(w.sum() for w in weights) * (n - 2) / n)
    roots = [np.sqrt(w[:-1] * w[1:]) for w in weights]
    moment = sum(np.dot(v, e[:-1] * e[1:]) for v, e in zip(roots, residuals)) / (sum(v.sum() for v in roots) * (pairs - 2) / pairs * scale)
    scores = [k @ e for k, e in zip(operators, residuals)]
    influence = [np.linalg.solve(bread, score) for score in scores]
    robust = 1.25 * sum(np.outer(v, v) for v in influence)
    return rho - moment, beta, np.sqrt(np.diag(robust)), scale


def fit():
    clusters = [list(g) for _, g in groupby(observations(), key=lambda row: row['subject'])]
    rho = brentq(lambda value: evaluate(clusters, value)[0], -.8, .8, xtol=1e-13)
    _, beta, se, scale = evaluate(clusters, rho)
    return dict(observations=sum(map(len, clusters)), clusters=len(clusters), beta=beta.tolist(),
                standard_error=se.tolist(), rho=rho, pearson_scale=scale)


if __name__ == '__main__':
    print(json.dumps(fit(), indent=2))
