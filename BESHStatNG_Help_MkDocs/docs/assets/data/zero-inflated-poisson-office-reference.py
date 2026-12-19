"""Fit the worked Office ZIP examples by direct observed likelihood with SciPy."""

import json

import numpy as np
from scipy.optimize import brentq, minimize
from scipy.special import expit, gammaln


def worked_data():
    groups = [
        (-1, -1, [0, 0, 0, 0, 1, 1, 1, 2, 2, 2, 3, 4]),
        (-1, +1, [0, 0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3]),
        (+1, -1, [0, 0, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6]),
        (+1, +1, [0, 0, 0, 0, 0, 0, 1, 2, 3, 4, 5, 6]),
    ]
    y, x, z, offset = np.asarray([
        (count, count_x, zero_z, [-0.15, 0.15][j % 2])
        for count_x, zero_z, counts in groups for j, count in enumerate(counts)
    ]).T
    return y, np.column_stack((np.ones(y.size), x)), np.column_stack((np.ones(y.size), z)), offset


def observed(params, y, x, z, offset):
    count_eta = x @ params[:x.shape[1]] + offset
    zero_eta = z @ params[x.shape[1]:]
    count_mean = np.exp(count_eta)
    pi = expit(zero_eta)
    log_pi = -np.logaddexp(0, -zero_eta)
    log_one_minus_pi = -np.logaddexp(0, zero_eta)
    log_zero = np.logaddexp(log_pi, log_one_minus_pi - count_mean)
    log_mass = np.where(y == 0, log_zero,
                        log_one_minus_pi - count_mean + y * count_eta - gammaln(y + 1))
    responsibility = np.where(y == 0, np.exp(log_pi - log_zero), 0)
    score = np.concatenate((x.T @ ((1 - responsibility) * (y - count_mean)), z.T @ (responsibility - pi)))
    return log_mass.sum(), score, count_mean, pi, np.exp(log_zero), responsibility


def result(params, y, x, z, offset):
    log_likelihood, score, count_mean, pi, zero_probability, responsibility = observed(params, y, x, z, offset)
    n, k = len(y), len(params)
    mean = (1 - pi) * count_mean
    variance = mean * (1 + pi * count_mean)
    return {
        "coefficients": params.tolist(), "logLikelihood": log_likelihood, "score": score.tolist(),
        "aic": -2 * log_likelihood + 2 * k,
        "aicc": -2 * log_likelihood + 2 * k + 2 * k * (k + 1) / (n - k - 1),
        "bic": -2 * log_likelihood + k * np.log(n),
        "firstRow": dict(countMean=count_mean[0], structuralZeroProbability=pi[0],
                         marginalMean=mean[0], totalZeroProbability=zero_probability[0],
                         responsibility=responsibility[0], pearsonResidual=(y[0] - mean[0]) / np.sqrt(variance[0])),
    }


def main():
    y, x, z, offset = worked_data()

    def objective(params):
        log_likelihood, score, *_ = observed(params, y, x, z, offset)
        return -log_likelihood, -score

    fitted = minimize(objective, [0.7, 0.3, -0.8, 0.5], jac=True, method="BFGS", options={"gtol": 1e-8})
    assert np.linalg.norm(fitted.jac, ord=np.inf) < 1e-7, fitted.message

    initial_y = np.asarray([0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3, 3])
    count_mean = brentq(lambda value: value / -np.expm1(-value) - 2, 1, 2, xtol=1e-14)
    pi = 1 - 1 / count_mean
    params = np.asarray([np.log(count_mean), np.log(pi / (1 - pi))])
    ones = np.ones((initial_y.size, 1))
    intercept_only = result(params, initial_y, ones, ones, np.zeros(initial_y.size))
    print(json.dumps({"worked": result(fitted.x, y, x, z, offset), "interceptOnly": intercept_only}, indent=2))


if __name__ == "__main__":
    main()
