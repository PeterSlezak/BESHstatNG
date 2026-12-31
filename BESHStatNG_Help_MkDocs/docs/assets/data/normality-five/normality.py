"""Independent Decimal calculations for two fitted-normal tests.

Run: python normality.py normality.csv
Run the five reference samples: python normality.py --acceptance
Requires Python 3.10+ and the standard library.
"""
import argparse
import csv
from decimal import Decimal as D, getcontext, localcontext
from statistics import NormalDist

getcontext().prec = 75
PI = D("3.14159265358979323846264338327950288419716939937510582097494459230781640628620899862803482534211706798214808651")
APPROXIMATION_LIMIT = "p < 7.37 × 10⁻¹⁰ (approximation limit)"


def _positive_normal_tail(x):
    """Survival at x >= 0, evaluated with guard digits by the caller."""
    tolerance = D(1).scaleb(6 - getcontext().prec)
    if x <= 3:
        # Keep the erf series in the central region, where cancellation is modest.
        y = x / D(2).sqrt()
        term = total = y
        for k in range(1, 512):
            term *= -(y * y) / k
            addend = term / (2 * k + 1)
            total += addend
            # Once the terms decrease, the first omitted term bounds the remainder.
            if k > y * y and abs(addend) <= tolerance:
                return D("0.5") - total / PI.sqrt()
        raise ArithmeticError("The central normal integral did not converge.")

    density = (-x * x / 2).exp() / (2 * PI).sqrt()
    if not density:
        return D(0)

    # Laplace's continued fraction for the Mills ratio is 1/(x+1/(x+2/(x+...))).
    # Consecutive convergents bracket the ratio for positive x.
    a_previous, a = D(1), x
    b_previous, b = D(0), D(1)
    previous = b / a
    for k in range(1, 8193):
        a_previous, a = a, x * a + k * a_previous
        b_previous, b = b, x * b + k * b_previous
        ratio = b / a
        if abs(ratio - previous) <= tolerance * ratio:
            return density * ratio
        previous = ratio
    raise ArithmeticError("The normal-tail continued fraction did not converge.")


def normal_survival(x):
    """Upper tail of the standard normal, with 24 guard digits."""
    if not x.is_finite():
        raise ValueError("The normal argument must be finite.")
    with localcontext() as context:
        context.prec += 24
        upper = _positive_normal_tail(x.copy_abs())
        result = upper if x >= 0 else 1 - upper
        if not 0 <= result <= 1:
            raise ArithmeticError("The computed normal tail is outside [0, 1].")
    return +result


def normal_cdf(x):
    return normal_survival(x.copy_negate())


def quantile(p):
    # The binary64 seed initializes Newton iteration at decimal precision.
    x = D(NormalDist().inv_cdf(float(p)))
    tolerance = D(1).scaleb(4 - getcontext().prec)
    sqrt_two_pi = (2 * PI).sqrt()
    for _ in range(8):
        density = (-x * x / 2).exp() / sqrt_two_pi
        step = (normal_cdf(x) - p) / density
        x -= step
        if abs(step) <= tolerance * max(D(1), abs(x)):
            return x
    raise ArithmeticError("The normal quantile iteration did not converge.")


def cvm_probability(t):
    if t < D("0.0275"):
        return 1 - (D("-13.953") + D("775.5") * t - D("12542.61") * t**2).exp()
    if t < D("0.051"):
        return 1 - (D("-5.903") + D("179.546") * t - D("1515.29") * t**2).exp()
    if t < D("0.092"):
        return (D("0.886") - D("31.62") * t + D("10.897") * t**2).exp()
    if t < D("1.1"):
        return (D("1.111") - D("34.242") * t + D("12.832") * t**2).exp()
    return None


def _centered(values, minimum, maximum=None):
    numbers = list(map(D, values))
    if any(not value.is_finite() for value in numbers):
        raise ValueError("All observations must be finite.")
    n = len(numbers)
    if n < minimum or (maximum is not None and n > maximum):
        size = f"{minimum} to {maximum}" if maximum is not None else f"at least {minimum}"
        raise ValueError(f"This test requires {size} observations.")
    numbers.sort()
    width = numbers[-1] - numbers[0]
    if not width:
        raise ValueError("A constant sample has no fitted spread.")
    shifted = [(value - numbers[0]) / width for value in numbers]
    mean = sum(shifted) / n
    return [value - mean for value in shifted]


def shapiro_francia(values):
    centered = _centered(values, 5, 5000)
    n = len(centered)
    scores = [quantile((i + D("0.625")) / (n + D("0.25"))) for i in range(n)]
    score_mean = sum(scores) / n
    scores = [q - score_mean for q in scores]
    sxx = sum(x * x for x in centered)
    slope = sum(x * q for x, q in zip(centered, scores)) / sum(q * q for q in scores)
    complement = sum((x - slope * q)**2 for x, q in zip(centered, scores)) / sxx
    w_prime = 1 - complement
    if not complement:
        return w_prime, D(1)
    u, v = D(n).ln(), D(n).ln().ln()
    mu = D("-1.2725") + D("1.0521") * (v - u)
    sigma = D("1.0308") - D("0.26758") * (v + 2 / u)
    return w_prime, normal_survival((complement.ln() - mu) / sigma)


def cramer_von_mises(values):
    centered = _centered(values, 8)
    n = len(centered)
    sd = (sum(x * x for x in centered) / (n - 1)).sqrt()
    w2 = 1 / D(12 * n) + sum(
        (normal_cdf(value / sd) - (i + D("0.5")) / n)**2
        for i, value in enumerate(centered)
    )
    return w2, cvm_probability((1 + D("0.5") / n) * w2)


def fitted_tests(values):
    values = list(values)
    return (*shapiro_francia(values), *cramer_von_mises(values))


def _acceptance_groups():
    return {f"1…{n - 1}, {last}": [*range(1, n), last]
            for n, last in [(10, 10), (10, 16), (10, 18), (10, 30), (20, 1000)]}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv_file", nargs="?", default="normality.csv")
    parser.add_argument("--acceptance", action="store_true")
    args = parser.parse_args()
    if args.acceptance:
        groups = _acceptance_groups()
    else:
        with open(args.csv_file, newline="", encoding="utf-8-sig") as source:
            reader = csv.DictReader(source)
            rows = list(reader)
        groups = {name: [row[name] for row in rows] for name in reader.fieldnames}
    for name, values in groups.items():
        try:
            w_prime, sf_p = shapiro_francia(values)
            sf = f"W'={w_prime:.24g}, SF p={sf_p:.24g}"
        except ValueError as error:
            sf = f"Shapiro–Francia unavailable ({error})"
        try:
            w2, cvm_p = cramer_von_mises(values)
            cvm = f"W²={w2:.24g}, " + (f"CvM p={cvm_p:.24g}" if cvm_p is not None else APPROXIMATION_LIMIT)
        except ValueError as error:
            cvm = f"Cramér–von Mises unavailable ({error})"
        print(f"{name}: {sf}, {cvm}")
