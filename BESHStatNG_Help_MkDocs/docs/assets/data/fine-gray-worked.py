"""Independent worked control for Fine-Gray on the six rows in Help."""
from decimal import Decimal as D, localcontext
from fractions import Fraction as Q
import sys

DATA = "ID\tTime\tStatus\tx\nA\t1\t2\t1\nB\t2\t0\t0\nC\t3\t1\t0\nD\t3\t1\t1\nE\t4\t1\t0\nF\t4\t1\t1\n"


def main():
    if "--tsv" in sys.argv:
        print(DATA, end="")
        return
    records = [(int(t), int(s), int(x)) for _, t, s, x in (line.split("\t") for line in DATA.splitlines()[1:])]
    with localcontext() as context:
        context.prec = 50
        ratio = 5 / D(63).sqrt()
        jumps = []
        null_cox_score = Q(0)
        survival, aj = Q(1), Q(0)
        for time in sorted({t for t, _, _ in records}):
            at_risk = [(t, s, x) for t, s, x in records if t >= time]
            current = [(t, s, x) for t, s, x in at_risk if t == time]
            targets = [x for _, s, x in current if s == 1]
            aj += survival * Q(len(targets), len(at_risk))
            survival *= 1 - Q(sum(s != 0 for _, s, _ in current), len(at_risk))
            if not targets:
                continue
            null_cox_score += sum(targets) - Q(len(targets) * sum(x for _, _, x in at_risk), len(at_risk))
            weight = Q(1)
            for censor_time in {t for t, s, _ in records if 1 <= t < time and s == 0}:
                y = sum(t >= censor_time for t, _, _ in records)
                d = sum(t == censor_time and s == 0 for t, s, _ in records)
                weight *= Q(y-d, y)
            denom = sum(ratio**x for _, _, x in at_risk) + D(weight.numerator)/D(weight.denominator)*ratio
            jumps.append(D(len(targets))/denom)
        assert null_cox_score == 0 and aj == Q(5, 6)
        cumulative = sum(jumps)
        values = {"beta": ratio.ln(), "sHR": ratio, "jump3": jumps[0], "jump4": jumps[1], "baseline4": cumulative,
                  "CIF4_x0": 1-(-cumulative).exp(), "CIF4_x1": 1-(-cumulative*ratio).exp(),
                  "cause_specific_beta": 0, "AJ_target4": D(aj.numerator)/D(aj.denominator)}
        values["shift200_baseline4"] = cumulative * (-200 * ratio.ln()).exp()
        # Matched profiles in the translated design retain the centered hazards.
        values["shift200_CIF4_x200"] = values["CIF4_x0"]
        values["shift200_CIF4_x201"] = values["CIF4_x1"]
        print("quantity,value")
        for label, value in values.items():
            print(f"{label},{value:.17g}")


if __name__ == "__main__":
    main()
