"""Reproduce the two hand controls with Python's standard library."""

from itertools import combinations
from math import exp, fsum, log


CONTROL_A = [
    (1, 1, 1, "A"), (2, 0, 0, "A"), (3, 1, 1, "B"),
    (4, 0, 0, "B"), (5, 1, 0, "C"), (6, 0, 1, "C"),
]
CONTROL_B = [(1, 1, 0, ""), (1, 1, 1, ""), (2, 0, 0, ""), (2, 0, 1, "")]


def evaluate(rows, beta, ties):
    log_likelihood = score = information = 0.0
    for stratum, time in sorted({(s, t) for t, event, _, s in rows if event}):
        risk = [x for t, _, x, s in rows if s == stratum and t >= time]
        failures = [x for t, event, x, s in rows if s == stratum and t == time and event]
        count = len(failures)
        total = sum(failures)
        log_likelihood += beta * total
        score += total
        if ties == "exact":
            scores = [sum(subset) for subset in combinations(risk, count)]
            steps = [(scores, [exp(beta * x) for x in scores])]
        else:
            steps = []
            for step in range(count):
                fraction = step / count if ties == "efron" else 0
                weights = [exp(beta * x) for x in risk]
                weights += [-fraction * exp(beta * x) for x in failures]
                steps.append((risk + failures, weights))
        for values, weights in steps:
            denominator = fsum(weights)
            mean = fsum(x * w for x, w in zip(values, weights)) / denominator
            log_likelihood -= log(denominator)
            score -= mean
            information += fsum(w * (x - mean) ** 2 for x, w in zip(values, weights)) / denominator
    return log_likelihood, score, information


def show(label, rows, ties):
    lower, upper = -10.0, 10.0
    for _ in range(60):
        beta = (lower + upper) / 2
        if evaluate(rows, beta, ties)[1] > 0:
            lower = beta
        else:
            upper = beta
    beta = (lower + upper) / 2
    fitted, _, information = evaluate(rows, beta, ties)
    null = evaluate(rows, 0, ties)[0]
    print(f"{label} {ties} beta={beta:.12g} HR={exp(beta):.12g} "
          f"variance={1 / information:.12g} null={null:.12g} fitted={fitted:.12g}")


if __name__ == "__main__":
    pooled_a = [(time, event, x, "") for time, event, x, _ in CONTROL_A]
    for method in ("breslow", "efron", "exact"):
        show("A stratified", CONTROL_A, method)
        show("A pooled", pooled_a, method)
        show("B", CONTROL_B, method)
