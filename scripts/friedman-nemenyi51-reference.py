"""Independent 04A.51 reference: stdlib normal-range integration, not Core code.

SciPy/NumPy are optional probes only; this script never installs dependencies.
Maximum-conditioned defining integrals use libm erfc and adaptive Simpson panels.
The upper tail is integrated directly and scaled, never obtained as 1-CDF.
"""
import argparse
import csv
import importlib.util
import json
import math
from pathlib import Path
import platform
import time


def log_phi_cdf(x):
    if x >= 0:
        return math.log1p(-0.5 * math.erfc(x / math.sqrt(2)))
    value = 0.5 * math.erfc(-x / math.sqrt(2))
    return math.log(value) if value else -math.inf


def simpson(f, a, b, tolerance, depth=20):
    middle = (a + b) / 2
    fa, fm, fb = f(a), f(middle), f(b)
    whole = (b - a) * (fa + 4 * fm + fb) / 6

    def split(a, b, fa, fm, fb, whole, tolerance, depth):
        c = (a + b) / 2
        fl, fr = f((a + c) / 2), f((c + b) / 2)
        left = (c - a) * (fa + 4 * fl + fm) / 6
        right = (b - c) * (fm + 4 * fr + fb) / 6
        error = left + right - whole
        if abs(error) <= 15 * tolerance:
            return left + right + error / 15
        if depth == 0:
            raise ArithmeticError(('independent quadrature did not converge', a, b, fa, fm, fb, error, tolerance))
        return (split(a, c, fa, fl, fm, left, tolerance / 2, depth - 1) +
                split(c, b, fm, fr, fb, right, tolerance / 2, depth - 1))

    return split(a, b, fa, fm, fb, whole, tolerance, depth)


def probability(q, k, upper=True, tolerance=2e-12, logarithmic=False):
    if q == 0:
        return (0.0 if upper else -math.inf) if logarithmic else (1.0 if upper else 0.0)
    power = k - 1
    # Mills upper bound on k*(k-1)*P(Z1-Z2 > q), also a useful tail scale.
    scale = (math.log(k * power) - q*q/4 - math.log(q / math.sqrt(2)) -
             math.log(2*math.pi)/2) if upper and q > 2 else 0.0

    def log_integrand(x):
        cdf = log_phi_cdf(x)
        ratio = log_phi_cdf(x - q) - cdf
        if upper:
            if ratio < -700:
                conditional = math.log(power) + ratio
            elif ratio >= 0:
                conditional = 0.0
            else:
                log_complement = math.log1p(-math.exp(ratio)) if ratio < -math.log(2) else math.log(-math.expm1(ratio))
                conditional = math.log(-math.expm1(power * log_complement))
            log_value = math.log(k) - x*x/2 - math.log(2*math.pi)/2 + power*cdf + conditional
        else:
            if q < 0.01:
                # Positive composite Simpson rule across the narrow normal
                # interval avoids subtracting nearly equal libm CDF values.
                midpoint = x-q/2
                weights = [1, 4, 2, 4, 2, 4, 2, 4, 1]
                average = math.fsum(w*math.exp(-midpoint*t-t*t/2)
                                   for i, w in enumerate(weights) for t in [q*(i/8-0.5)]) / 24
                log_interval = math.log(q)-midpoint*midpoint/2-math.log(2*math.pi)/2+math.log(average)
            else:
                if ratio >= 0:
                    return -math.inf
                log_interval = cdf + (math.log1p(-math.exp(ratio)) if ratio < -math.log(2) else math.log(-math.expm1(ratio)))
            log_value = math.log(k) - x*x/2 - math.log(2*math.pi)/2 + power*log_interval
        return log_value

    # Unit panels prevent an adaptive rule from missing a narrow/moving mode.
    # Max/min outside these bounds contributes negligible relative mass for
    # this compact q<=55/k<=200 verification matrix (checked with wider bounds).
    left, right = -12, max(14, math.ceil(q/2) + 12)
    if not upper:
        scale = max(log_integrand(x/4) for x in range(4*left, 4*right+1))
    def integrand(x):
        return math.exp(log_integrand(x)-scale)
    value = sum(simpson(integrand, x, x+1, tolerance / (right-left)) for x in range(left, right))
    log_value = math.log(value)+scale if value else -math.inf
    return log_value if logarithmic else math.exp(log_value)


def critical(alpha, k):
    upper = alpha <= 0.5
    target = math.log(alpha if upper else 1-alpha)
    low, high = 0.0, 8.0
    while (probability(high, k, upper, logarithmic=True) > target if upper else probability(high, k, upper, logarithmic=True) < target):
        high *= 2
    for _ in range(55):
        mid = (low + high)/2
        value = probability(mid, k, upper, logarithmic=True)
        if (value > target if upper else value < target):
            low = mid
        else:
            high = mid
    return (low + high)/2


def ranks(row):
    ordered = sorted(enumerate(row), key=lambda item: item[1])
    result = [0.0]*len(row)
    start = 0
    while start < len(row):
        end = start+1
        while end < len(row) and ordered[end][1] == ordered[start][1]:
            end += 1
        for position in range(start, end):
            result[ordered[position][0]] = (start+1+end)/2
        start = end
    return result


def worked_fixtures():
    return {
        'worked': [[1, 2, 3], [4, 4, 1], [9, 2, 2], [5, 5, 5]],
        'missing': [[1, 2, 3], [9, 2, 2], [5, 5, 5]],
        'identical': [[1, 1, 1], [2, 2, 2], [3, 3, 3]],
        'equal': [[1, 2, 3], [2, 3, 1], [3, 1, 2]],
        'four': [[i+1, i+2, i+3, i+4] for i in range(12)],
        'mixed': [[1, 1, 3, 4], [1, 2, 2, 4]]*6,
    }


def write_pair_reference(path):
    output = []
    quantiles, tails = {}, {}
    for name, data in worked_fixtures().items():
        b, k = len(data), len(data[0])
        rank_rows = [ranks(row) for row in data]
        sums = list(map(sum, zip(*rank_rows)))
        scale = math.sqrt(k*(k+1)/(12*b))
        for alpha in [0.05, 0.01]:
            key = (k, alpha)
            if key not in quantiles:
                quantiles[key] = critical(alpha, k)
            qcritical = quantiles[key]
            for i in range(k-1):
                for j in range(i+1, k):
                    difference = (sums[i]-sums[j])/b
                    q = abs(difference)/scale
                    key = (k, q)
                    if key not in tails:
                        tails[key] = probability(q, k)
                    output.append(dict(case=name, blocks=b, k=k, alpha=alpha, i=i+1, j=j+1,
                                       difference=difference, q=q, p=tails[key], cd=qcritical*scale,
                                       qcritical=qcritical, reject=abs(difference)>qcritical*scale))
    with path.open('w', newline='', encoding='utf-8') as stream:
        writer = csv.DictWriter(stream, fieldnames=list(output[0]), delimiter='\t', lineterminator='\n')
        writer.writeheader()
        writer.writerows(output)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('inputs', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--pairs', type=Path)
    args = parser.parse_args()
    results = []
    for row in json.loads(args.inputs.read_text()):
        print(row, flush=True)
        start = time.perf_counter()
        k, value = row['k'], row['input']
        got = critical(value, k) if row['kind'] == 'critical' else probability(value, k)
        results.append(dict(**row, value=got, seconds=time.perf_counter()-start))
    args.output.write_text(json.dumps(dict(python=platform.python_version(),
        optional_packages={p: bool(importlib.util.find_spec(p)) for p in ['scipy', 'numpy', 'scikit_posthocs']},
        algorithm='maximum-conditioned direct normal-range tail / adaptive Simpson with unit panels',
        results=results), indent=2))
    if args.pairs:
        write_pair_reference(args.pairs)


if __name__ == '__main__':
    main()
