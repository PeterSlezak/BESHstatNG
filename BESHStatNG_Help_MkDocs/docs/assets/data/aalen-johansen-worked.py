"""Exact point estimates for the ten-subject competing-risks example."""
from fractions import Fraction
import sys

DATA = (
    ("S01", 0, 0), ("S02", 1, 1), ("S03", 1, 2), ("S04", 1, 0),
    ("S05", 2, 0), ("S06", 3, 1), ("S07", 3, 1), ("S08", 3, 2),
    ("S09", 4, 2), ("S10", 4, 0),
)


def main():
    if "--tsv" in sys.argv[1:]:
        print("ID\tTime\tStatus")
        for row in DATA:
            print(*row, sep="\t")
        return

    survival, cif1, cif2 = Fraction(1), Fraction(0), Fraction(0)
    print("Time,Y,d1,d2,Censored,Survival,CIF1,CIF2")
    for time in sorted({time for _, time, _ in DATA}):
        risk = sum(t >= time for _, t, _ in DATA)
        censors, d1, d2 = [sum(t == time and s == code for _, t, s in DATA) for code in (0, 1, 2)]
        cif1 += survival * Fraction(d1, risk)
        cif2 += survival * Fraction(d2, risk)
        survival *= Fraction(risk - d1 - d2, risk)
        assert survival + cif1 + cif2 == 1
        print(time, risk, d1, d2, censors, float(survival), float(cif1), float(cif2), sep=",")
    assert (survival, cif1, cif2) == (Fraction(7, 45), Fraction(19, 45), Fraction(19, 45))


if __name__ == "__main__":
    main()
