"""Reproduce the classical Deming example with the Python standard library."""
from math import hypot, isclose, sqrt
from statistics import mean

x = [1, 2, 4, 7, 9, 13, 16, 20]
y = [5, 4, 11, 12, 18, 22, 25, 31]
error_ratio = 4.0  # Var(X error) / Var(Y error)
delta = 1 / error_ratio

center_x, center_y = mean(x), mean(y)
xx = sum((a - center_x)**2 for a in x)
yy = sum((b - center_y)**2 for b in y)
xy = sum((a - center_x) * (b - center_y) for a, b in zip(x, y))
difference = yy - delta * xx
radius = hypot(difference, 2 * sqrt(delta) * xy)
slope = ((difference + radius) / (2 * xy) if difference >= 0
         else 2 * delta * xy / (radius - difference))
intercept = center_y - slope * center_x
fitted = [intercept + slope * a for a in x]
residual_sd = sqrt(sum((b - predicted)**2 for b, predicted in zip(y, fitted))
                   / ((len(x) - 2) * (1 + slope * slope)))

assert isclose(slope, 1.4229554435709972, rel_tol=1e-12)
assert isclose(intercept, 3.1934010078610253, rel_tol=1e-12)
assert isclose(residual_sd, 0.9257522136125332, rel_tol=1e-12)
print(f"Slope {slope:.10f}, intercept {intercept:.10f}, residual SD {residual_sd:.10f}")
print(f"Fitted line: ({x[0]}, {fitted[0]:.10f}) to ({x[-1]}, {fitted[-1]:.10f})")


def classical_fit(xs, ys, error_ratio, estimate_intercept=True):
    mx = mean(xs) if estimate_intercept else 0
    my = mean(ys) if estimate_intercept else 0
    centered = [(a - mx, b - my) for a, b in zip(xs, ys)]
    delta = 1 / error_ratio
    covariance = sum(a * b for a, b in centered)
    diagonal = sum(b * b - delta * a * a for a, b in centered)
    gap = hypot(diagonal, 2 * sqrt(delta) * covariance)
    slope = ((diagonal + gap) / (2 * covariance) if diagonal >= 0
             else 2 * delta * covariance / (gap - diagonal))
    return my - slope * mx, slope


negative = classical_fit([1, 2, 3], [5, 3, 1], 1)
origin = classical_fit([1, 2, 3], [3, 3, 6], 4, estimate_intercept=False)
assert negative == (7, -2)
assert origin[0] == 0 and isclose(origin[1], 1.995643261013669, rel_tol=1e-12)
print("Decreasing and through-origin fits", negative, origin)
