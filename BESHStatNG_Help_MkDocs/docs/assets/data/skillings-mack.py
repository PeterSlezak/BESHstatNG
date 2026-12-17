"""Skillings–Mack with pair co-observation covariance."""
from math import erfc, exp, pi, sqrt

rows = [[1,3,None,2], [2,None,4,None], [None,1,3,None], [2,4,3,None], [None,None,5,4]]
def skillings(rows):
    k = len(rows[0])
    score = [0.0] * k
    cov = [[0] * k for _ in range(k)]
    for row in rows:
        observed = [i for i, value in enumerate(row) if value is not None]
        m = len(observed)
        if m < 2:
            continue
        for i in observed:
            smaller = sum(row[j] < row[i] for j in observed)
            larger = sum(row[j] > row[i] for j in observed)
            score[i] += (smaller - larger) * sqrt(3 / (m + 1))
            for j in observed:
                cov[i][j] += m - 1 if i == j else -1
    system = [row[:-1] + [score[i]] for i, row in enumerate(cov[:-1])]
    for i, row in enumerate(system):
        pivot_row = max(range(i, len(system)), key=lambda j: abs(system[j][i]))
        system[i], system[pivot_row] = system[pivot_row], row
        row = system[i]
        pivot = row[i]
        if pivot == 0:
            return None
        system[i] = [value / pivot for value in row]
        for j in range(len(system)):
            if j != i:
                factor = system[j][i]
                system[j] = [x - factor * y for x, y in zip(system[j], system[i])]
    return sum(score[i] * row[-1] for i, row in enumerate(system))

stat = skillings(rows)
z = stat / 2
p = erfc(sqrt(z)) + 2 * sqrt(z / pi) * exp(-z)
assert abs(stat - 37 / 7) < 1e-12
print(f"Statistic = {stat:.15g}, df = 3, p = {p:.15g}")

isolated = [[1, 2, None], [2, 1, None]]
assert skillings(isolated) is None
bridged = skillings(isolated + [[None, 4, 5]])
assert abs(bridged - 1) < 1e-12
print(f"Bridged statistic = {bridged:.15g}, df = 2, p = {exp(-bridged / 2):.15g}")
