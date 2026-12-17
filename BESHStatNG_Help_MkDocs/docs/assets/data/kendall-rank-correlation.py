"""Independent Kendall tau-b and conditional labelled permutation examples."""
from collections import Counter
from itertools import combinations, permutations
from math import erfc, isclose, sqrt


def classify(x, y):
    counts = dict(concordant=0, discordant=0, x_only=0, y_only=0, joint=0)
    for i, j in combinations(range(len(x)), 2):
        sx = (x[i] > x[j]) - (x[i] < x[j])
        sy = (y[i] > y[j]) - (y[i] < y[j])
        if sx == sy == 0:
            group = "joint"
        elif sx == 0:
            group = "x_only"
        elif sy == 0:
            group = "y_only"
        else:
            group = "concordant" if sx == sy else "discordant"
        counts[group] += 1
    return counts


def score(counts):
    return counts["concordant"] - counts["discordant"]


def null_variance(x, y):
    def moments(values):
        groups = Counter(values).values()
        return (sum(t * (t - 1) * (2 * t + 5) for t in groups),
                sum(t * (t - 1) for t in groups),
                sum(t * (t - 1) * (t - 2) for t in groups))

    n = len(x)
    if n == 2:
        return 1.0
    m = n * (n - 1)
    ax, bx, cx = moments(x)
    ay, by, cy = moments(y)
    return (m * (2 * n + 5) - ax - ay) / 18 + bx * by / (2 * m) + cx * cy / (9 * m * (n - 2))


for x, y, expected in (
    ((1, 2, 3, 4, 5, 6), (1, 3, 2, 6, 5, 4), (7, 196, 671, 98)),
    ((1, 1, 2, 3, 3, 4), (1, 2, 2, 4, 4, 3), (8, 84, 688, 48)),
):
    counts = classify(x, y)
    n_pairs = sum(counts.values())
    observed = score(counts)
    denominator = sqrt((n_pairs - counts["x_only"] - counts["joint"])
                       * (n_pairs - counts["y_only"] - counts["joint"]))
    distribution = [score(classify(x, sample)) for sample in permutations(y)]
    absolute = sum(abs(sample) >= abs(observed) for sample in distribution)
    lower = sum(sample <= observed for sample in distribution)
    upper = sum(sample >= observed for sample in distribution)
    assert (observed, absolute, lower, upper) == expected
    variance = null_variance(x, y)
    normal = erfc(abs(observed) / sqrt(2 * variance))
    if counts["joint"]:
        assert isclose(variance, 24.6, rel_tol=2e-15)
        assert isclose(normal, .10675413758032229, rel_tol=2e-15)
    print("null variance", variance, "normal two-sided p", normal)
    print(counts, "tau-b", observed / denominator,
          "exact two-sided/lower/upper counts", (absolute, lower, upper), "/", len(distribution))
