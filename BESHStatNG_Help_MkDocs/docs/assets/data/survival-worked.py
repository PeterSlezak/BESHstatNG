"""Reproduce the two-group worked example using Python's standard library.

Time is exact and nonnegative. Status is 1 for an event and 0 for censoring.
Censors share the risk set with events at the same time and leave after the drop.
"""

from fractions import Fraction
from math import erfc, sqrt


DATA = (
    (1, 1, "A", "S1"),
    (2, 1, "A", "S2"),
    (2, 0, "A", "S1"),
    (4, 0, "A", "S2"),
    (1, 0, "B", "S2"),
    (2, 1, "B", "S1"),
    (3, 1, "B", "S2"),
    (4, 1, "B", "S1"),
)


def curve(group):
    rows = [row for row in DATA if row[2] == group]
    survival = Fraction(1)
    points = []
    for time in sorted({row[0] for row in rows}):
        risk = sum(row[0] >= time for row in rows)
        events = sum(row[0] == time and row[1] == 1 for row in rows)
        censors = sum(row[0] == time and row[1] == 0 for row in rows)
        survival *= Fraction(risk - events, risk)
        points.append((time, risk, events, censors, survival))
    return points


def components(rows):
    """Unweighted score and tied-event hypergeometric variance for group A."""
    score = Fraction(0)
    variance = Fraction(0)
    for time in sorted({row[0] for row in rows if row[1] == 1}):
        risk = sum(row[0] >= time for row in rows)
        risk_a = sum(row[0] >= time and row[2] == "A" for row in rows)
        events = sum(row[0] == time and row[1] == 1 for row in rows)
        events_a = sum(row[0] == time and row[1] == 1 and row[2] == "A" for row in rows)
        proportion = Fraction(risk_a, risk)
        score += events_a - events * proportion
        if risk > 1:
            variance += events * proportion * (1 - proportion) * Fraction(risk - events, risk - 1)
    return score, variance


def comparison(stratified):
    groups = (
        [[row for row in DATA if row[3] == stratum] for stratum in sorted({row[3] for row in DATA})]
        if stratified else [DATA]
    )
    score, variance = (sum(component) for component in zip(*(components(rows) for rows in groups)))
    statistic = score**2 / variance
    return score, variance, statistic, erfc(sqrt(float(statistic) / 2))


if __name__ == "__main__":
    for group in ("A", "B"):
        print(group, [(t, n, d, c, str(s)) for t, n, d, c, s in curve(group)])
    pooled = comparison(False)
    stratified = comparison(True)
    assert pooled[:3] == (Fraction(-1, 3), Fraction(101, 90), Fraction(10, 101))
    assert stratified[:3] == (0, Fraction(17, 18), 0)
    for label, (score, variance, statistic, p_value) in (("Pooled", pooled), ("Stratified", stratified)):
        print(f"{label} score {score}, variance {variance}, chi-square {float(statistic):.15g}, df 1, p {p_value:.15g}")
