"""Reproduce the five advanced sample-size examples. Requires SciPy."""
from math import ceil, log, sqrt
from statistics import NormalDist
from scipy.stats import f, t

ALPHA = 0.01
POWER = 0.90
Z = NormalDist().inv_cdf(1 - ALPHA / 2) + NormalDist().inv_cdf(POWER)


def events(hr, variance, r_squared=0):
    return ceil(Z**2 / ((1 - r_squared) * variance * log(hr)**2))


def shares(ratio):
    return ratio / (1 + ratio), 1 / (1 + ratio)


def icc_power(subjects):
    measurements = 5
    scale = lambda rho: 1 + measurements * rho / (1 - rho)
    df = (subjects - 1, subjects * (measurements - 1))
    return f.sf(f.isf(ALPHA, *df) * scale(0.45) / scale(0.70), *df)


def half_width(pairs):
    return t.isf(ALPHA / 2, pairs - 1) * 3.4 * sqrt(1 / pairs + 2.5758**2 / (2 * (pairs - 1)))


control_share, experimental_share = shares(1.7)
log_rank = events(0.7, control_share * experimental_share)
event_fraction = control_share * 0.57 + experimental_share * 0.21
initial = ceil(log_rank / event_fraction)
experimental = ceil(initial / 2.7)
control = ceil(1.7 * experimental)
assert (log_rank, initial, control, experimental, control + experimental) == (502, 1150, 725, 426, 1151)
print(f"Log-rank: {log_rank} events, fraction {event_fraction:.12g}, initial {initial}, arms {control}+{experimental}")

p, q = shares(1.4)
for label, hr, variance, r2, rate, target in [
    ("binary", 0.68, p * q, 0.30, 0.225, (588, 2614)),
    ("continuous", 1.45, 0.65**2, 0.26, 0.62, (345, 557)),
]:
    d = events(hr, variance, r2)
    assert (d, ceil(d / rate)) == target
    print(f"Cox {label}: {d} events, {ceil(d / rate)} subjects, or {d} events with enrollment omitted")

n = next(n for n in range(2, 1000) if icc_power(n) >= POWER)
assert n == 39 and icc_power(38) < POWER
print(f"ICC: {n} subjects, power {icc_power(n):.12f}, previous {icc_power(n-1):.12f}")

pairs = next(n for n in range(3, 2000) if half_width(n) <= 0.53)
assert pairs == 1184 and half_width(1183) > 0.53
print(f"LoA precision: {pairs} pairs, half-width {half_width(pairs):.12f}, previous {half_width(pairs-1):.12f}")


# Corrective stress tests. These fixtures deliberately include raw API values.
from math import hypot
from scipy.special import betainc, betainccinv

a, b = NormalDist().inv_cdf(0.975), NormalDist().inv_cdf(0.8)
for hr, qc, qe, r, correct in [
    (300, 0.025, 0.99, 1.01, (1, 3, 2)),
    (4, 0.01, 0.80, 1.864, (18, 43, 23)),
    (2, 0.01, 0.975, 2.568, (81, 211, 82)),
]:
    target = ((a + b) / log(hr))**2
    pc, pe = shares(r)
    events_required = ceil(target / (pc * pe))
    start = ceil(ceil(events_required / (pc * qc + pe * qe)) / (1 + r))
    for e in range(start, start + 5):
        c = ceil(r * e)
        expected = c * qc + e * qe
        information = expected * c * e / (c + e)**2
        if expected >= events_required and information >= target:
            break
    assert (events_required, c, e) == correct
    print(f"Log-rank verified allocation: {events_required} events, {c}+{e}, power {NormalDist().cdf(abs(log(hr))*sqrt(information)-a):.10f}")

def icc_miss(n, rho0, rho1, m, alpha):
    a, b = (n - 1) / 2, n * (m - 1) / 2
    x = betainccinv(a, b, alpha)
    y = 1 - x
    scale = ((1 + (m - 1) * rho0) * (1 - rho1)) / ((1 + (m - 1) * rho1) * (1 - rho0))
    return betainc(a, b, x * scale / (y + x * scale))

for n, rho0, rho1, m, alpha, beta in [
    (2, 0, 0.6, 536870913, .05, .2),
    (7695, .5, .51, 100000000, .05, .2),
    (42, 0, .8, 3, 1e-18, .2), (68, 0, .8, 3, .05, 1e-18),
]:
    miss = icc_miss(n, rho0, rho1, m, alpha)
    assert miss <= beta and (n == 2 or icc_miss(n - 1, rho0, rho1, m, alpha) > beta)
    print(f"ICC boundary: {n} subjects, miss {miss:.12g}")

for n, normalized_target, multiplier, alpha in [
    (15, 1, 1.96, .05), (11, 5e199, 1e200, .05), (267, 1, 1.96, 1e-18),
]:
    def width_ratio(pairs):
        return t.isf(alpha / 2, pairs - 1) * hypot(1 / sqrt(pairs), multiplier / sqrt(2 * (pairs - 1)))
    assert width_ratio(n) <= normalized_target < width_ratio(n - 1)
    print(f"LoA boundary: {n} pairs, normalized width {width_ratio(n):.12g}")
