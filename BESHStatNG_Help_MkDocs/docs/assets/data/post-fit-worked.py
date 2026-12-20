"""Reproduce the Cox, MMRM and LMM Office post-fit worked controls."""

import math

from scipy.stats import t


def emit(label, **fields):
    print(label, *(f"{name}=" + ",".join(f"{value:.12g}" for value in values)
                   for name, values in fields.items()))


observations = [(1, 1, 1, "A"), (2, 0, 0, "A"), (3, 1, 1, "B"),
                (4, 0, 0, "B"), (5, 1, 0, "C"), (6, 0, 1, "C")]
beta = math.log(2)
slots = [1, 0, 1, 2]
for profile in (0, 1):
    risk_sets = {time: sum(math.exp(beta * x) for stop, _, x, group in observations
                           if group == "A" and stop >= time)
                 for time, event, _, group in observations if group == "A" and event}
    hazard = [math.exp(beta * profile) * sum(1 / risk for event, risk in risk_sets.items() if event <= slot)
              for slot in slots]
    emit(f"cox_profile_{profile}", times=slots, hazard=hazard, survival=[math.exp(-h) for h in hazard])
emit("cox_ties", increments=[2 / 4, 1 / 4 + 1 / 3, 2 / 4])

pairs = [(1, 2), (2, 5), (4, 5), (5, 8)]
n = len(pairs)
means = [sum(column) / n for column in zip(*pairs)]
changes = [late - early for early, late in pairs]
change = sum(changes) / n
variance = sum((value - change) ** 2 for value in changes) / (n - 1) / n
df = n * 2 - 2
se = math.sqrt(variance)
margin = t.ppf(.975, df) * se
for direction in (1, -1):
    effect = direction * change
    emit(f"mmrm_direction_{direction}", means=means, estimate=[effect], variance=[variance],
         df=[df], interval=[effect - margin, effect + margin], p=[2 * t.sf(abs(effect) / se, df)])

within = sum((value - change) ** 2 for value in changes) / (2 * (n - 1))
subject_means = [(early + late) / 2 for early, late in pairs]
population_mean = sum(subject_means) / n
between = sum((value - population_mean) ** 2 for value in subject_means) / (n - 1) - within / 2
blups = [between / (between + within / 2) * (value - population_mean) for value in subject_means]
emit("lmm_variance", between=[between], within=[within], blup=blups)
for subject, (pair, blup) in enumerate(zip(pairs, blups), start=1):
    conditional = [value + blup for value in means]
    emit(f"lmm_s{subject}", marginal=means, conditional=conditional,
         marginal_residual=[y - fitted for y, fitted in zip(pair, means)],
         conditional_residual=[y - fitted for y, fitted in zip(pair, conditional)])
