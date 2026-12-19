"""Verify the Office Binomial GLM example with NumPy, SciPy and statsmodels."""

import numpy as np
from scipy.stats import norm
import statsmodels.api as sm


def treatment_design(group, levels):
    """Keep the intercept and indicator columns in the explicit level order."""
    return np.column_stack([np.ones(len(group)), *(group == level for level in levels[1:])])


def contrast(fit, vector, alpha):
    estimate = vector @ fit.params
    variance = vector @ fit.cov_params() @ vector
    standard_error = np.sqrt(variance)
    z = estimate / standard_error
    margin = norm.isf(alpha / 2) * standard_error
    return np.array([estimate, variance, standard_error, z, 2 * norm.sf(abs(z)),
                     estimate - margin, estimate + margin])


def main():
    group = np.repeat(["A", "B", "C"], 4)
    y = np.array([0, 0, 0, 1, 0, 0, 1, 1, 0, 1, 1, 1], dtype=float)
    design = treatment_design(group, ["A", "B", "C"])
    logit = sm.families.Binomial(link=sm.families.links.Logit())
    primary = sm.GLM(y, design, family=logit).fit(scale=1, tol=1e-12)
    expected_covariance = np.array([[4, -4, -4], [-4, 7, 4], [-4, 4, 8]]) / 3
    expected_probabilities = np.repeat([0.25, 0.5, 0.75], 4)
    np.testing.assert_allclose(primary.params, np.log([1 / 3, 3, 9]), atol=1e-8)
    np.testing.assert_allclose(primary.cov_params(), expected_covariance, atol=1e-7)
    np.testing.assert_allclose(primary.fittedvalues, expected_probabilities, atol=1e-8)
    comparison = contrast(primary, np.array([0, -1, 1]), alpha=0.05)
    np.testing.assert_allclose(comparison[:3], [np.log(3), 7 / 3, np.sqrt(7 / 3)], atol=1e-7)
    reverse = contrast(primary, np.array([0, 1, -1]), alpha=0.05)
    np.testing.assert_allclose(np.exp(reverse[-2:]), 1 / np.exp(comparison[-2:][::-1]))
    rebased = sm.GLM(y, treatment_design(group, ["B", "A", "C"]), family=logit).fit(scale=1)
    np.testing.assert_allclose(rebased.fittedvalues, primary.fittedvalues, atol=1e-8)
    indicators = np.column_stack([group == label for label in ["A", "B", "C"]])
    groups_only = sm.GLM(y, indicators, family=logit).fit(scale=1)
    np.testing.assert_allclose(np.exp(groups_only.params), [1 / 3, 1, 3], atol=1e-8)
    np.testing.assert_allclose(np.mean((y - primary.fittedvalues) ** 2), 5 / 24)
    # Use the exact theoretical probabilities for the deterministic tie check.
    predicted_event = expected_probabilities >= 0.5
    assert tuple(np.bincount(y[predicted_event].astype(int), minlength=2)) == (3, 5)
    assert tuple(np.bincount(y[~predicted_event].astype(int), minlength=2)) == (3, 1)

    # Separate continuous/interaction example with a Probit link.
    weighted_group = np.repeat(["A", "B", "C"], 12)
    weighted_design = treatment_design(weighted_group, ["A", "B", "C"])
    x = np.tile(np.repeat([-1.0, 1.0], 6), 3)
    events = [1, 3, 2, 4, 4, 5]
    weighted_y = np.concatenate([np.arange(6) < count for count in events]).astype(float)
    interaction = np.column_stack([weighted_design, x, weighted_design[:, 1] * x, weighted_design[:, 2] * x])
    offset = np.tile([0.1, -0.15, 0.08, 0, 0.11, -0.3], 6)
    prior_weight = np.tile([1.0, 1.5, 0.8, 1.25, 2.0, 0.6], 6)
    # freq_weights multiplies each Bernoulli log likelihood in the fit. Use
    # physical row counts for comparisons with Office residual degrees of freedom.
    probit = sm.families.Binomial(link=sm.families.links.Probit())
    weighted = sm.GLM(weighted_y, interaction, family=probit, offset=offset,
                      freq_weights=prior_weight).fit(scale=1, tol=1e-12)
    physical_residual_df = len(weighted_y) - interaction.shape[1]
    new_row = np.array([[1, 0, 1, 0.25, 0, 0.25]])
    new_prob = weighted.predict(exog=new_row, offset=np.array([0.10]))
    assert np.isfinite(weighted.cov_params()).all()
    assert np.all((weighted.fittedvalues > 0) & (weighted.fittedvalues < 1))
    np.testing.assert_allclose(new_prob, norm.cdf(new_row @ weighted.params + 0.1))
    print("Logit coefficients:", primary.params)
    print("Covariance:\n", primary.cov_params())
    print("C versus B odds ratio and 95% limits:", np.exp(comparison[[0, -2, -1]]))
    print("Unweighted Brier score:", np.mean((y - primary.fittedvalues) ** 2))
    print("Weighted Probit coefficients:", weighted.params)
    print("Weighted Probit physical residual df:", physical_residual_df)
    print("Weighted Probit new event probability:", new_prob[0])


if __name__ == "__main__":
    main()
