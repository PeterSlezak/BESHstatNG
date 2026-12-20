"""Balanced Gaussian LMM control. Run with NumPy, or add --tsv for the worksheet."""
import sys

import numpy as np


Y = np.array([[6.5, 6, 8.5], [5.5, 10, 11.5], [10.5, 10, 12.5], [9.5, 14, 15.5]])
X = np.column_stack((np.ones(3), [-1, 0, 1]))


def emit(label, **fields):
    print(label, *(f"{name}=" + ",".join(f"{v:.12g}" for v in np.ravel(value))
                   for name, value in fields.items()))


if "--tsv" in sys.argv:
    print("Subject\tX\tY")
    for group, values in enumerate(Y, 1):
        for predictor, response in zip(X[:, 1], values):
            print(f"S{group}\t{predictor:g}\t{response:g}")
    sys.exit(0)

groups, block_size = Y.shape
n, p = Y.size, X.shape[1]
subject_coef = np.linalg.lstsq(X, Y.T, rcond=None)[0].T
within = Y - subject_coef @ X.T
centered = subject_coef - subject_coef.mean(axis=0)

for reml in (True, False):
    method = "REML" if reml else "ML"
    between_df = groups - int(reml)
    remaining_df = groups * (block_size - 1) - int(reml)
    slope_residual = np.sum(within**2) / (n - groups * p)
    intercept_residual = (np.sum(within**2) +
                          np.sum(X[:, 1]**2) * np.sum(centered[:, 1]**2)) / remaining_df
    slope_g = centered.T @ centered / between_df - slope_residual * np.linalg.inv(X.T @ X)
    intercept_g = np.array([[np.sum(centered[:, 0]**2) / between_df -
                             intercept_residual / block_size]])
    summaries = []
    for variant, z, g, residual in (("intercept", X[:, :1], intercept_g, intercept_residual),
                                     ("slope", X, slope_g, slope_residual)):
        v = z @ g @ z.T + residual * np.eye(block_size)
        solved_x = np.linalg.solve(v, X)
        information = groups * X.T @ solved_x
        beta = np.linalg.solve(information, solved_x.T @ Y.sum(axis=0))
        marginal = X @ beta
        deviations = Y - marginal
        solved = np.linalg.solve(v, deviations.T)
        blup = (g @ z.T @ solved).T
        conditional = marginal + blup @ z.T
        objective = (n - p if reml else n) * np.log(2 * np.pi)
        objective += groups * np.linalg.slogdet(v)[1] + np.sum(deviations * solved.T)
        if reml:
            objective += np.linalg.slogdet(information)[1]
        q = z.shape[1]
        k = q * (q + 1) // 2 + 1 + (0 if reml else p)
        aic, bic = objective + 2 * k, objective + np.log(n) * k
        summaries.append(np.array([aic, bic]))
        emit(f"{method}-{variant}", beta=beta, se=np.sqrt(np.diag(np.linalg.inv(information))),
             g=g, r=residual, v=v, blup=blup, conditional=conditional,
             conditional_residual=Y-conditional, k=k, log_likelihood=-objective/2,
             objective=objective, aic=aic, bic=bic)
    emit(f"{method}-slope-minus-intercept", delta_aic_bic=summaries[1] - summaries[0])
