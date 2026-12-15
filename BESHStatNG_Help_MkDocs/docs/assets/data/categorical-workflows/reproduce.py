"""Independent worked categorical calculations. Python 3 standard library only."""
import csv
from fractions import Fraction
from itertools import combinations
from math import comb, erfc, exp, factorial, log, prod, sqrt
from pathlib import Path
from statistics import NormalDist

SOURCE = Path(__file__).with_name("worked-counts.csv")
with SOURCE.open(newline="", encoding="utf-8-sig") as file:
    RECORDS = tuple(csv.DictReader(file))

ALPHA = .05
CRITICAL = NormalDist().inv_cdf(1 - ALPHA / 2)


def records(workflow, example, stratum=""):
    return [entry for entry in RECORDS if
            (entry["workflow"], entry["example"], entry["stratum"]) == (workflow, example, stratum)]


def matrix(workflow, example, stratum=""):
    cells = records(workflow, example, stratum)
    rows = tuple(dict.fromkeys(entry["row"] for entry in cells))
    columns = tuple(dict.fromkeys(entry["column"] for entry in cells))
    lookup = {(item["row"], item["column"]): int(item["count"]) for item in cells}
    if len(lookup) != len(cells):
        raise ValueError(f"{example}: repeated cell")
    return [[lookup[(row, column)] for column in columns] for row in rows]


def results(prefix, **values):
    for name, value in values.items():
        print(f"{prefix}.{name}\t{float(value):.16g}")


def margins(table):
    rows = tuple(map(sum, table))
    columns = tuple(map(sum, zip(*table)))
    return rows, columns, sum(rows)


def expected_counts(table):
    rows, columns, total = margins(table)
    return [[Fraction(r * c, total) for c in columns] for r in rows]


def pearson(table):
    expected = expected_counts(table)
    return sum((observed - mean) ** 2 / mean for row, means in zip(table, expected)
               for observed, mean in zip(row, means) if mean)


def fisher(table):
    observed = table[0][0]
    rows, cols, n = margins(table)
    lower = max(0, cols[0] - rows[1])
    upper = min(rows[0], cols[0])
    support = range(lower, upper + 1)
    weights = {x: Fraction(comb(rows[0], x) * comb(rows[1], cols[0] - x), comb(n, cols[0])) for x in support}
    assert sum(weights.values()) == 1
    mass = weights[observed]
    return (mass, sum(w for x, w in weights.items() if x <= observed),
            sum(w for x, w in weights.items() if x >= observed),
            sum(w for w in weights.values() if w <= mass),
            min(sum(w for x, w in weights.items() if x <= observed and w <= mass),
                sum(w for x, w in weights.items() if x >= observed and w <= mass)))


def cornfield(table):
    rows, cols, _ = margins(table)
    a = table[0][0]
    lo, hi = max(0, cols[0] - rows[1]), min(rows[0], cols[0])
    support = tuple(range(lo, hi + 1))
    logs = tuple(log(comb(rows[0], x) * comb(rows[1], cols[0] - x)) for x in support)

    def tail(theta, upper):
        log_weights = [base + theta * (x - a) for base, x in zip(logs, support)]
        scale = max(log_weights)
        weights = [exp(v - scale) for v in log_weights]
        selection = sum(w for w, x in zip(weights, support) if (x > a if upper else x < a))
        return (selection + weights[a - lo] / 2) / sum(weights)

    def solve(upper):
        left, right = -60., 60.
        for _ in range(110):
            middle = (left + right) / 2
            if (tail(middle, upper) < ALPHA / 2) == upper:
                left = middle
            else:
                right = middle
        return exp((left + right) / 2)

    return solve(True), solve(False)


def probability_two_sided_binomial(k, n):
    if n == 0:
        return Fraction(1)
    return min(Fraction(1), Fraction(2 * sum(comb(n, i) for i in range(min(k, n-k)+1)), 2**n))


def wilson(x, n):
    p = x/n
    scale = 1+CRITICAL**2/n
    center = (p+CRITICAL**2/(2*n))/scale
    half = CRITICAL*sqrt(p*(1-p)/n+(CRITICAL/(2*n))**2)/scale
    return center-half, center+half


def newcombe(x, n, y, m, phi=0):
    p, q = x/n, y/m
    lp, up = wilson(x, n)
    lq, uq = wilson(y, m)

    def width(left, right):
        return sqrt(left**2 + right**2 - 2*phi*left*right)

    return p-q, p-q-width(p-lp, uq-q), p-q+width(up-p, q-lq)


def make_two_by_two():
    for example in ("ordinary", "fisher-classic-reference", "fisher-tie-reference", "fisher-filtered-tail"):
        table = matrix("2x2", example)
        mass, tail_l, tail_r, ordered, filtered = fisher(table)
        results(f"two_by_two.{example}", observed_mass=mass, inclusive_lower=tail_l,
                inclusive_upper=tail_r, exact_two_sided_reference=ordered, filtered_one_sided=filtered)
    ordinary = matrix("2x2", "ordinary")
    (a,b), (c,d) = ordinary
    odds = a*d/(b*c)
    risk = (a/(a+c))/(b/(b+d))
    woolf = CRITICAL*sqrt(1/a+1/b+1/c+1/d)
    wald = CRITICAL*sqrt(c/(a*(a+c))+d/(b*(b+d)))
    cornfield_low,cornfield_high = cornfield(ordinary)
    chi = pearson(ordinary)
    results("two_by_two.ordinary", chi_square=chi, pearson_p=erfc(sqrt(chi/2)),
            sample_odds_ratio=odds, odds_woolf_lower=odds*exp(-woolf), odds_woolf_upper=odds*exp(woolf),
            odds_cornfield_lower=cornfield_low, odds_cornfield_upper=cornfield_high,
            column_risk_ratio=risk, risk_wald_lower=risk*exp(-wald), risk_wald_upper=risk*exp(wald),
            paired_discordant_ratio=b/c, paired_p=probability_two_sided_binomial(b,b+c))


def make_proportions():
    totals = [int(entry["count"]) for entry in records("proportions", "single")]
    n,x = totals
    lo,hi = wilson(x,n)
    results("proportions.single", rate=x/n, lower=lo, upper=hi, exact_binomial_p=probability_two_sided_binomial(x,n))
    n,x,m,y = map(lambda entry:int(entry["count"]),records("proportions","independent"))
    contrast,lo,hi = newcombe(x,n,y,m)
    results("proportions.independent", first_rate=x/n, second_rate=y/m, contrast=contrast, lower=lo, upper=hi)
    for name, margin in (("noninferiority-tail", .1), ("equivalence-tail", .1), ("equivalence-containment", .3)):
        n, x, m, y = (int(entry["count"]) for entry in records("proportions", name))
        p, q = x/n, y/m
        se = sqrt(p*(1-p)/n+q*(1-q)/m)
        lower = erfc((q-p+margin)/(se*sqrt(2)))/2
        if name == "noninferiority-tail":
            results("proportions."+name, lower_p=lower)
        else:
            upper = erfc((margin-(q-p))/(se*sqrt(2)))/2
            results("proportions."+name, lower_p=lower, upper_p=upper, combined_p=max(lower,upper))
    n,x,y,both = map(lambda entry:int(entry["count"]),records("proportions","paired"))
    first,second,neither = x+both,y+both,n-x-y-both
    d = both*neither-x*y
    adjusted = max(0,d-n/2) if d >= 0 else d
    denom = sqrt(first*(n-first)*second*(n-second))
    contrast,lo,hi = newcombe(first,n,second,n,adjusted/denom if denom else 0)
    results("proportions.paired", neither=neither, first_rate=first/n, second_rate=second/n,
            contrast=contrast, lower=lo, upper=hi, exact_discordant_p=probability_two_sided_binomial(x,x+y))


def exact_rectangular(table):
    rows, columns, total = margins(table)

    def alloc(capacity, n):
        if len(capacity) == 1:
            if 0 <= n <= capacity[0]:
                yield (n,)
            return
        min_x = max(0, n-sum(capacity[1:]))
        for x in range(min_x,min(n,capacity[0])+1):
            for rest in alloc(capacity[1:], n-x):
                yield (x,*rest)

    def allocations(row_totals, capacity):
        if len(row_totals) == 1:
            yield (capacity,)
            return
        for row in alloc(capacity,row_totals[0]):
            for rest in allocations(row_totals[1:],tuple(c-v for c,v in zip(capacity,row))):
                yield (row,*rest)

    scale = Fraction(prod(map(factorial, rows)) * prod(map(factorial, columns)), factorial(total))
    threshold = prod(factorial(x) for row in table for x in row)
    mass, exact = Fraction(), Fraction()
    for allocation in allocations(rows, columns):
        denom = prod(factorial(x) for row in allocation for x in row)
        probability = scale/denom
        mass += probability
        if denom >= threshold:
            exact += probability
    assert mass == 1
    return scale/threshold, exact


def ordinal(table):
    rows, columns, n = margins(table)
    cells = [(i,j,count) for i,row in enumerate(table) for j,count in enumerate(row)]
    agreements = disagreements = distinct_rows = distinct_cols = 0
    for (r,c,a),(s,d,b) in combinations(cells,2):
        weighted = a*b
        u = (s-r)*(d-c)
        agreements += weighted if u>0 else 0
        disagreements += weighted if u<0 else 0
        distinct_rows += weighted if s!=r else 0
        distinct_cols += weighted if d!=c else 0
    signed = agreements - disagreements

    def sign(x):
        return (x>0)-(x<0)

    influence = [(a, sum(b*sign((s-r)*(d-c)) for s,d,b in cells), n-rows[r]) for r,c,a in cells]
    variance = sum(a*(v-2*signed/n)**2 for a,v,_ in influence)
    m = min(len(rows),len(columns))
    d_b = sqrt(distinct_rows*distinct_cols)
    d_c = (m-1)*n*n/(2*m)
    d_g = agreements+disagreements
    adjusted_d_variance = sum(a*(distinct_rows*v-signed*w)**2 for a,v,w in influence)
    estimators = (("tau_b",signed/d_b,sqrt(variance)/d_b),
                  ("tau_c",signed/d_c,sqrt(variance)/d_c),
                  ("gamma",signed/d_g,sqrt(variance)/d_g),
                  ("somers_d",signed/distinct_rows,sqrt(adjusted_d_variance)/distinct_rows**2))
    bounds = []
    for name,estimate,se in estimators:
        lo,hi = estimate-CRITICAL*se,estimate+CRITICAL*se
        bounds.extend((lo,hi))
        results("rxc.ordinal."+name,estimate=estimate,lower=lo,upper=hi)
    results("rxc.ordinal",common_axis_min=min(-1,*bounds),common_axis_max=max(1,*bounds))


def make_rxc():
    table = matrix("rxc", "ordered")
    n = margins(table)[2]
    stat = pearson(table)
    mass, ffh = exact_rectangular(table)
    results("rxc.ordered", chi_square=stat, df=2, pearson_p=exp(-stat/2),
            cramers_v=sqrt(stat/n), phi=sqrt(stat/n), contingency=sqrt(stat/(stat+n)),
            observed_mass=mass, exact_ffh_reference=ffh)
    mass, ffh = exact_rectangular(matrix("rxc", "ffh-tied"))
    results("rxc.ffh-tied", observed_mass=mass, exact_ffh_reference=ffh)
    mass, ffh = exact_rectangular(matrix("rxc", "ffh-near-tie"))
    results("rxc.ffh-near-tie", observed_mass=mass, exact_ffh_reference=ffh)
    trend(table, "rxc.trend")
    trend(matrix("rxc", "empty-trend"), "rxc.empty-trend")
    ordinal(table)


def trend(table, prefix):
    stat = pearson(table)
    n = margins(table)[2]
    counts,second=table
    total=tuple(a+b for a,b in zip(counts,second))
    categories=range(len(total))
    rate=Fraction(sum(counts),n)
    center=Fraction(sum(k*m for k,m in zip(categories,total)),n)
    s=sum(k*(x-m*rate) for k,x,m in zip(categories,counts,total))
    variance=rate*(1-rate)*sum(m*(k-center)**2 for k,m in zip(categories,total))
    linear=s*s/variance
    departure=stat-linear
    df = sum(bool(group) for group in total)-2
    assert df == 1
    results(prefix, linear=linear, linear_p=erfc(sqrt(linear/2)),
            departure=departure, departure_p=erfc(sqrt(departure/2)))


def make_mantel():
    for name in ("stacked","below-half","original-margins"):
        strata=tuple(dict.fromkeys(entry["stratum"] for entry in RECORDS if
                                  (entry["workflow"],entry["example"])==("mantel-haenszel",name)))
        S=V=R=Q=s1=s2=s3=Fraction()
        for i,k in enumerate(strata,1):
            (a,b),(c,d)=matrix("mantel-haenszel",name,k)
            if not all((a+b,c+d,a+c,b+d)):
                results(f"mantel.{name}.stratum_{i}", included=0)
                continue
            if 0 in (a,b,c,d):
                a,b,c,d=tuple(Fraction(v)+Fraction(1,2) for v in (a,b,c,d))
            n=a+b+c+d
            delta=a-Fraction((a+b)*(a+c),n)
            var=Fraction((a+b)*(a+c)*(b+d)*(c+d),n*n*(n-1))
            same,other=Fraction(a*d,n),Fraction(b*c,n)
            p,q=Fraction(a+d,n),Fraction(b+c,n)
            S,V,R,Q=S+delta,V+var,R+same,Q+other
            s1,s2,s3=s1+p*same,s2+p*other+q*same,s3+q*other
            results(f"mantel.{name}.stratum_{i}",score=delta,variance=var,or_numerator=same,or_denominator=other)
        statistic=max(0,abs(S)-Fraction(1,2))**2/V
        odds=R/Q
        width=CRITICAL*sqrt((s1/R**2+s2/(R*Q)+s3/Q**2)/2)
        results(f"mantel.{name}",score=S,variance=V,chi_square=statistic,p=erfc(sqrt(statistic/2)),
                pooled_odds_ratio=odds,lower=odds*exp(-width),upper=odds*exp(width))


if __name__=="__main__":
    make_two_by_two()
    make_proportions()
    make_rxc()
    make_mantel()
