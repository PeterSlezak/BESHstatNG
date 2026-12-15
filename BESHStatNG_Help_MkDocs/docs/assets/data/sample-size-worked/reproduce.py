"""Reproduce the sizing examples with Python 3 and SciPy.

The statistical kernels use installed SciPy quantiles, not BESHStat functions.
Trace values make the known integer allocation and refinement policy explicit.
"""
import csv
import math
import sys
from pathlib import Path

from scipy.stats import norm, t


PAIRED = "PairedTTest"
UNPAIRED = "UnpairedTTest"
UNPAIRED_NI = "NonInferiorityUnpairedTTest"
UNPAIRED_EQ = "EquivalenceUnpairedTTest"
SINGLE = "SingleProportion"
PROP = "IndependentProportions"
PROP_NI = "NonInferiorityIndependentProportions"
PROP_EQ = "EquivalenceIndependentProportions"
INT_MAX = 2**31 - 1


def checked_count(count):
    if not 0 <= count <= INT_MAX:
        raise OverflowError(count)
    return count


def t_design(delta, sd, alpha_tail, beta, ratio=None):
    """Find the first feasible count that satisfies the Student t criterion."""
    weight = 1 if ratio is None else 1 + 1 / ratio
    scale = abs(sd / delta) * math.sqrt(weight)
    tails = [alpha_tail, beta]

    def control(n):
        return 0 if ratio is None else math.floor(ratio * n)

    def df(n):
        return n - 1 if ratio is None else n * (1 + ratio) - 2

    def fits(n):
        return n + control(n) <= INT_MAX

    def target(n):
        return (scale * math.fsum(t.isf(tails, df(n))))**2

    def passes(n):
        if df(n) <= 0 or (ratio is not None and (control(n) == 0 or n + control(n) <= 2)):
            return False
        return n > target(n)

    # Search from the full admissible lower end, independent of the normal
    # starting estimate. A failed capacity check ends the search.
    low, high = 1, INT_MAX + 1
    while low < high:
        candidate = (low + high) // 2
        if not fits(candidate) or passes(candidate):
            high = candidate
        else:
            low = candidate + 1
    chosen = low
    if not fits(chosen) or not passes(chosen):
        raise OverflowError("No qualifying design within the supported integer range")
    assert chosen == 1 or not passes(chosen - 1)
    values = {"NumberOfPairs": checked_count(chosen)} if ratio is None else {
        "NumberOfControls": checked_count(control(chosen)),
        "NumberOfExperimental": checked_count(chosen),
    }
    return values, dict(df_at_returned_count=df(chosen), threshold=target(chosen))


def proportion_design(pc, pe, ratio, alpha_tail, beta, boundary=None):
    """Solve the unequal allocation Wald equation plus the historical correction."""
    weight_c, weight_e = ratio / (1 + ratio), 1 / (1 + ratio)
    pe0 = pe if boundary is None else pc + boundary
    pool = weight_c * pc + weight_e * pe0
    var_common = pool * (1 - pool) * (1 + 1 / ratio)
    var_alt = pc * (1 - pc) / ratio + pe * (1 - pe)
    distance = abs(pe - pc - (boundary or 0))
    nstar = ((norm.isf(alpha_tail) * math.sqrt(var_common) +
              norm.isf(beta) * math.sqrt(var_alt)) / distance)**2
    ne = checked_count(math.ceil(nstar))
    continuity = (1 + 1 / ratio) / (2 * distance)
    corrected_star = ((math.sqrt(ne) + math.sqrt(ne + 4 * continuity)) / 2)**2
    ncorr = checked_count(math.ceil(corrected_star))
    control_round = math.floor if boundary is None else math.ceil
    counts = dict(UncorrectedNumberOfControls=checked_count(control_round(ratio * ne)),
                  UncorrectedNumberOfExperimental=ne,
                  CorrectedNumberOfControls=checked_count(control_round(ratio * ncorr)),
                  CorrectedNumberOfExperimental=ncorr)
    return counts, dict(pool=pool, null_variance=var_common, alternative_variance=var_alt,
                        leading_unrounded=nstar, corrected_unrounded=corrected_star)


def expected(case):
    a, b = case["alpha"], case["beta"]
    method, x = case["method"], case["values"]
    if case["qualification"] == "domain":
        return None, None
    if method in {PAIRED, UNPAIRED}:
        return t_design(x[0], x[1], a / 2, b, x[2] if method == UNPAIRED else None)
    if method in {UNPAIRED_NI, UNPAIRED_EQ}:
        effect, margin, sd, ratio = x
        lower, lower_trace = t_design(margin + effect, sd, a, b, ratio)
        if method == UNPAIRED_NI:
            return lower, lower_trace
        upper, upper_trace = t_design(margin - effect, sd, a, b, ratio)
        result = {k: max(lower[k], upper[k]) for k in lower}
        result.update({"LowerBound" + k: v for k, v in lower.items()})
        result.update({"UpperBound" + k: v for k, v in upper.items()})
        result["DrivingBound"] = "Lower bound" if result["NumberOfControls"] == lower["NumberOfControls"] and result["NumberOfExperimental"] == lower["NumberOfExperimental"] else "Upper bound"
        return result, dict(lower=lower_trace, upper=upper_trace)
    if method == SINGLE:
        p, p0 = x
        nstar = p * (1 - p) * ((norm.isf(a / 2) + norm.isf(b)) / (p - p0))**2
        return {"NumberOfSubjects": checked_count(math.ceil(nstar))}, dict(leading_unrounded=nstar)
    pc, pe = x[:2]
    if method == PROP:
        return proportion_design(pc, pe, x[2], a / 2, b)
    margin, ratio = x[2:]
    lower, lower_trace = proportion_design(pc, pe, ratio, a, b, -margin)
    if method == PROP_NI:
        return lower, lower_trace
    swapped, upper_trace = proportion_design(pe, pc, 1 / ratio, a, b, -margin)
    upper = {key: swapped[key.replace("Controls", "Experimental") if "Controls" in key else key.replace("Experimental", "Controls")] for key in swapped}
    result = {key: max(value, upper[key]) for key, value in lower.items()}
    result["DrivingBound"] = "Lower bound" if sum(v for k, v in lower.items() if k.startswith("Corrected")) >= sum(v for k, v in upper.items() if k.startswith("Corrected")) else "Upper bound"
    for prefix, component in (("LowerBound", lower), ("UpperBound", upper)):
        result.update({prefix + key: value for key, value in component.items()})
    checked_count(sum(lower[key] for key in lower if key.startswith("Corrected")))
    checked_count(sum(upper[key] for key in upper if key.startswith("Corrected")))
    return result, dict(lower=lower_trace, upper=upper_trace)


def main(path):
    with path.open(encoding="utf-8", newline="") as stream:
        rows = list(csv.DictReader(stream))
    for row in rows:
        values = [float(row[f"input_value_{index}"]) for index in range(1, 5) if row[f"input_value_{index}"]]
        result, _ = expected(dict(alpha=float(row["alpha"]), beta=float(row["beta"]),
                                  values=values, method=row["variant"], qualification="match"))
        for prefix in ("", "Uncorrected", "Corrected"):
            control = prefix + "NumberOfControls"
            if control in result:
                result[prefix + "TotalSubjects"] = result[control] + result[prefix + "NumberOfExperimental"]
        for name, actual in result.items():
            saved = row[name]
            assert (int(saved) if isinstance(actual, int) else saved) == actual, (row["case"], name, saved, actual)
        print(row["case"] + " " + ", ".join(f"{key}={value}" for key, value in result.items()))
    assert {row["variant"] for row in rows} == {PAIRED, UNPAIRED, UNPAIRED_NI, UNPAIRED_EQ, SINGLE, PROP, PROP_NI, PROP_EQ}
    print(f"Verified {len(rows)} scenarios")


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("worked-sizing.csv"))
