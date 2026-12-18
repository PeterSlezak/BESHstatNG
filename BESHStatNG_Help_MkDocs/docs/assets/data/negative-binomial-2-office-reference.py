"""Verify the Office NB2 worked example using only the Python standard library."""

import json
import math
import platform

GROUPS = ((0, 0, 1, 3, 6), (0, 1, 2, 7, 10))
COUNTS = tuple(y for group in GROUPS for y in group)
GROUP_MEANS = tuple(sum(group) / len(group) for group in GROUPS)
MEANS = tuple(mu for group, mu in zip(GROUPS, GROUP_MEANS) for _ in group)


def full_log_mass(y, mu, theta):
    log_rising_part = math.fsum(math.log1p(j / theta) for j in range(y))
    return (
        log_rising_part + y * math.log(mu)
        - math.lgamma(y + 1) - (theta + y) * math.log1p(mu / theta)
    )


def size_score(theta):
    return math.fsum(
        math.fsum(1 / (theta + j) for j in range(y))
        - math.log1p(mu / theta) + (mu - y) / (theta + mu)
        for y, mu in zip(COUNTS, MEANS)
    )


def solve_size():
    lower, upper = 0.25, 4.0
    assert size_score(lower) > 0 > size_score(upper)
    while upper - lower > 1e-14:
        middle = (lower + upper) / 2
        if size_score(middle) > 0:
            lower = middle
        else:
            upper = middle
    return (lower + upper) / 2


def main():
    theta = solve_size()
    alpha = 1 / theta
    log_likelihood = math.fsum(
        full_log_mass(y, mu, theta) for y, mu in zip(COUNTS, MEANS)
    )
    poisson_limit = math.fsum(
        y * math.log(mu) - mu - math.lgamma(y + 1)
        for y, mu in zip(COUNTS, MEANS)
    )
    size_information = math.fsum(
        math.fsum(1 / (theta + j) ** 2 for j in range(y))
        - mu / (theta * (theta + mu)) + (mu - y) / (theta + mu) ** 2
        for y, mu in zip(COUNTS, MEANS)
    )
    # Each group's sum of residuals is zero, so the size/mean information cross terms vanish.
    alpha_se = 1 / (theta ** 2 * math.sqrt(size_information))
    intercept_variance, group_one_variance = (
        (1 / mu + alpha) / len(group) for mu, group in zip(GROUP_MEANS, GROUPS)
    )
    covariance = (
        (intercept_variance, -intercept_variance),
        (-intercept_variance, intercept_variance + group_one_variance),
    )
    n = len(COUNTS)
    k = len(GROUPS) + 1
    print(json.dumps({
        "python": platform.python_version(),
        "meanCoefficients": [math.log(GROUP_MEANS[0]), math.log(GROUP_MEANS[1] / GROUP_MEANS[0])],
        "fittedGroupMeans": GROUP_MEANS,
        "theta": theta,
        "alpha": alpha,
        "alphaSeObserved": alpha_se,
        "fullLogLikelihood": log_likelihood,
        "poissonLimitLogLikelihood": poisson_limit,
        "profileSizeScore": size_score(theta),
        "conditionalCoefficientCovariance": covariance,
        "residualDf": n - len(GROUPS),
        "aic": -2 * log_likelihood + 2 * k,
        "bic": -2 * log_likelihood + math.log(n) * k,
    }, indent=2))


if __name__ == "__main__":
    main()
