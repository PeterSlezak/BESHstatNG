"""Reproduce the two Office Gamma GLM controls and a weighted-offset example.

Run with Python, NumPy and statsmodels. Prior weights affect the information
and Pearson numerator. Residual df remains the number of rows minus rank.
"""

import numpy as np
import statsmodels.api as sm


def verify(y, design, weights, offset, link):
    family = sm.families.Gamma(link=link)
    fit = sm.GLM(y, design, family=family, var_weights=weights, offset=offset).fit(
        maxiter=100, tol=1e-12
    )
    assert fit.converged
    mu = np.asarray(fit.fittedvalues)
    relative = (y - mu) / mu
    # Near equality, avoid cancellation in t - log(1+t).
    unit_dev = 2 * np.where(
        abs(relative) < 1e-4,
        relative**2 * (1 / 2 - relative / 3 + relative**2 / 4 - relative**3 / 5),
        relative - np.log1p(relative),
    )
    df = len(y) - np.linalg.matrix_rank(design)
    dispersion = (weights @ relative**2) / df
    report_scale = (relative @ relative) / df
    working = weights / (mu * link.deriv(mu))**2
    information = (design.T * working) @ design
    covariance = dispersion * np.linalg.inv(information)
    np.testing.assert_allclose(fit.scale, dispersion, rtol=2e-8)
    np.testing.assert_allclose(fit.cov_params(), covariance, rtol=2e-6, atol=1e-8)
    return fit, mu, unit_dev, dispersion, report_scale, covariance


x = np.repeat([0.0, 1.0], 3)
y = np.array([1.0, 2.0, 3.0, 2.0, 4.0, 6.0])
design = np.column_stack((np.ones(6), x))
for link, beta, covariance, prediction in [
    (sm.families.links.InversePower(), [0.5, -0.25], [[1/48, -1/48], [-1/48, 5/192]], 8/3),
    (sm.families.links.Log(), [np.log(2), np.log(2)], [[1/12, -1/12], [-1/12, 1/6]], np.sqrt(8)),
]:
    fit, mu, unit_dev, phi, scale, cov = verify(y, design, np.ones(6), np.zeros(6), link)
    np.testing.assert_allclose(mu, [2, 2, 2, 4, 4, 4], atol=1e-8)
    np.testing.assert_allclose(fit.params, beta, atol=1e-8)
    np.testing.assert_allclose(cov, covariance, atol=1e-8)
    np.testing.assert_allclose([phi, scale, unit_dev.sum()], [0.25, 0.25, 4*np.log(4/3)], atol=1e-8)
    np.testing.assert_allclose(link.inverse(np.array([1, 0.5]) @ fit.params), prediction, atol=1e-8)
    print(type(link).__name__, "coefficients", fit.params, "deviance", unit_dev.sum(),
          "coefficient dispersion", phi, "new mean", prediction)

y = np.array([1.0, 2.0, 4.0])
_, mu, _, phi, scale, cov = verify(y, np.ones((3, 1)), np.array([2.0, 1.0, 1.0]),
                                  np.zeros(3), sm.families.links.Log())
np.testing.assert_allclose(mu, 2, atol=1e-8)
np.testing.assert_allclose([phi, scale, cov[0, 0]], [0.75, 0.625, 0.1875], atol=1e-8)
print(f"Weighted hand control: coefficient dispersion {phi:.7f}; reporting scale {scale:.7f}; covariance {cov[0,0]:.7f}")

i = np.arange(24)
group_b = (i >= 12).astype(float)
x = ((i % 12) - 5) / 5
offset = (i % 3 - 1) / 15
weights = 1 + (i % 4) / 3
design = np.column_stack((np.ones(24), x, group_b))
y = np.exp(design @ np.array([1.0, 0.3, -0.2]) + offset) * (1 + 0.1 * (i % 5 - 2))
log = sm.families.links.Log()
fit, _, _, phi, scale, cov = verify(y, design, weights, offset, log)
new_mean = log.inverse(np.array([1, 0.2, 1]) @ fit.params + 0.1)
print(f"Weighted offset example with reference A: new mean {new_mean:.7f}, "
      f"coefficient dispersion {phi:.7f}, reporting scale {scale:.7f}")
