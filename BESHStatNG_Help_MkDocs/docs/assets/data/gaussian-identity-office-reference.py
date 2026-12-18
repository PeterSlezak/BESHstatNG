"""Verify the Office Gaussian identity-link worked example with NumPy QR."""
import json

import numpy as np


def verify(prior):
    x = np.arange(4.0)
    y = np.array([1.5, 2, 4, 6.25])
    offset = np.array([0.5, -1, 2, 0.25])
    design = np.column_stack((np.ones(x.size), x))
    weights = np.asarray(prior)
    root = np.sqrt(weights)
    q, r = np.linalg.qr(root[:, None] * design)
    beta = np.linalg.solve(r, q.T @ (root * (y - offset)))
    fitted = design @ beta + offset
    residual = y - fitted
    rss = float((weights * residual) @ residual)
    scale = rss / (len(y) - len(beta))
    ri = np.linalg.solve(r, np.eye(len(beta)))
    return dict(beta=beta.tolist(), fitted=fitted.tolist(), residual=residual.tolist(), rss=rss,
                scale=scale, covariance=(scale * (ri @ ri.T)).tolist(),
                leverage=np.sum(q * q, axis=1).tolist(), prediction=float(beta @ [1, 4] - 2))


if __name__ == "__main__":
    print(json.dumps(dict(unweighted=verify([1, 1, 1, 1]), weighted=verify([1, 2, 1, 2])), indent=2))
