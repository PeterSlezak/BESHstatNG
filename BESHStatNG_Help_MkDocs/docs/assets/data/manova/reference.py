"""Run from any directory with NumPy and SciPy installed."""
import csv
import json
import sys
from itertools import combinations
from pathlib import Path

import numpy as np
import scipy
from scipy import linalg, stats

HERE = Path(__file__).resolve().parent


def criteria(h, e, q, v):
    p = e.shape[0]
    roots = linalg.eigvalsh(h, e)[::-1]
    s = min(p, q)
    pillai = sum(roots / (1 + roots))
    log_wilks = -sum(np.log1p(roots))
    lawley = sum(roots)
    roy = roots[0]
    b = ((p*p*q*q-4)/(p*p+q*q-5))**.5 if p*q > 2 and p*p+q*q > 5 else 1
    d2 = [s*(v-p+s), (v-(p-q+1)/2)*b-(p*q-2)/2, s*(v-p-1)+2, v-max(p,q)+q]
    d1 = [p*q]*3+[max(p,q)]
    ratio = [pillai/(s-pillai), np.expm1(-log_wilks/b), lawley/s, roy]
    f = np.array(ratio)*np.array(d2)/d1
    return dict(q=q, roots=roots.tolist(), H=h.tolist(), statistic=[pillai, np.exp(log_wilks), lawley, roy],
                df1=d1, df2=d2, F=f.tolist(), p=stats.f.sf(f,d1,d2).tolist())


def planned_weights(keys):
    labels = [" / ".join(k) for k in keys]
    with (HERE / "contrasts.csv").open(newline="", encoding="utf-8-sig") as stream:
        header, *rows = csv.reader(stream)
    if header[0] != "Contrast" or len(header) != len(labels) + 1 or set(header[1:]) != set(labels):
        raise ValueError("Coefficient header must map each cell exactly once")
    result = {}
    for row in rows:
        if len(row) != len(header) or not row[0] or row[0] in result:
            raise ValueError(f"Invalid coefficient row: {row}")
        weights = np.array([float(row[header.index(label)]) for label in labels])
        if not np.all(np.isfinite(weights)) or not np.any(weights) or abs(weights.sum()) > 1e-14 * sum(abs(weights)):
            raise ValueError(f"Invalid coefficients for {row[0]}")
        result[row[0]] = weights
    return result


def repeated_report(raw, cell, counts, unit, a, v):
    centered = raw - raw[0, 0]
    adjacent = np.diff(raw, axis=1)
    records = {}
    for key, y, l in [
        ("Occasion", adjacent, unit.mean(axis=0, keepdims=True)),
        ("Occasion:A", adjacent, a[1:] - a[0]),
        ("Average:A", centered.mean(axis=1, keepdims=True), a[1:] - a[0]),
    ]:
        means = np.array([y[cell == k].mean(axis=0) for k in range(len(counts))])
        error = y - means[cell]
        d = l @ means
        records[key] = criteria(d.T @ linalg.solve((l / counts) @ l.T, d, assume_a="pos"),
                                error.T @ error, len(l), v)
    pairs = {}
    alpha, m = .05, 12
    for label, weight in [("grand", unit.mean(axis=0))] + [(f"A{i+1}", w) for i, w in enumerate(unit)]:
        for i, j in combinations(range(raw.shape[1]), 2):
            y = raw[:, i] - raw[:, j]
            means = np.array([y[cell == k].mean() for k in range(len(counts))])
            residual = y - means[cell]
            difference = weight @ means
            se = np.sqrt(sum(weight**2 / counts) * (residual @ residual) / v)
            f = (difference / se)**2
            half = stats.t.isf(alpha / (2 * m), v) * se
            pairs[f"{label}:T{i+1}-T{j+1}"] = dict(difference=difference, SE=se, F=f, df1=1, df2=v,
                p=stats.f.sf(f, 1, v), intervalMethod="Bonferroni", interval=[difference-half, difference+half])
    cumulative = 0
    for rank, pair in enumerate(sorted(pairs.values(), key=lambda pair: pair["p"])):
        cumulative = min(1, max(cumulative, (m-rank)*pair["p"]))
        pair.update(Holm=cumulative, reject=bool(cumulative < alpha), members=m)
    return dict(terms=records, family="occasion-pairs", pairs=pairs)


def diagnostic_report(y, cell, counts):
    groups = [y[cell == k] for k in range(len(counts))]
    v_i = counts - 1
    v = v_i.sum()
    k = len(groups)
    p = y.shape[1]
    covariances = np.stack([np.cov(group, rowvar=False, ddof=1) for group in groups])
    pooled = np.average(covariances, weights=v_i, axis=0)
    M = v*np.linalg.slogdet(pooled).logabsdet - v_i @ np.linalg.slogdet(covariances).logabsdet
    M = float(max(0, M))
    c1 = (2*p**2+3*p-1)/(6*(p+1)*(k-1))*(np.sum(1/v_i)-1/v)
    c2 = (p-1)*(p+2)/(6*(k-1))*(np.sum(1/v_i**2)-1/v**2)
    d1 = (k-1)*p*(p+1)/2
    d2 = (d1+2)/abs(c2-c1*c1)
    f = M*(1-c1-d1/d2)/d1 if c2 > c1*c1 else (d2*M)/(d1*(d2/(1-c1+2/d2)-M))
    variances = [stats.levene(*(group[:,j] for group in groups), center="median") for j in range(p)]
    out = dict(box=dict(M=M, F=f, df1=d1, df2=d2, p=stats.f.sf(f,d1,d2)),
               brownForsythe=[dict(F=x.statistic, p=x.pvalue) for x in variances], HZ=[], distances={})
    for index, (group,cov) in enumerate(zip(groups,covariances,strict=True)):
        n = len(group)
        centered = group - group.mean(axis=0)
        squared = np.einsum("ni,in->n", centered, linalg.solve(cov,centered.T,assume_a="pos"))
        cutoff = (n-1)**2/n * stats.beta.ppf(.95,p/2,(n-p-1)/2)
        for row,d2 in zip(np.flatnonzero(cell == index),squared,strict=True):
            out["distances"][str(row)] = dict(D2=d2, cutoff=cutoff, flag=bool(d2>cutoff))
        # Standardize by the ML covariance and use all ordered pairs.
        observed = linalg.solve_triangular(linalg.cholesky(cov*(n-1)/n,lower=True),centered.T,lower=True).T
        from scipy.spatial.distance import cdist
        distances = cdist(observed, observed, "sqeuclidean")
        beta2 = .5*(n*(2*p+1)/4)**(2/(p+4))
        a, w = 1+2*beta2, (1+beta2)*(1+3*beta2)
        hz = n*(np.exp(-beta2*distances/2).mean() -
                2*(1+beta2)**(-p/2)*np.exp(-beta2*np.sum(observed**2,axis=1)/(2*(1+beta2))).mean() + a**(-p/2))
        mean = 1-a**(-p/2)*(1+p*beta2/a+p*(p+2)/2*beta2**2/a**2)
        var = (2*(1+4*beta2)**(-p/2) +
               2*a**(-p)*(1+2*p*beta2**2/a**2+3*p*(p+2)/4*beta2**4/a**4) -
               4*w**(-p/2)*(1+3*p/2*beta2**2/w+p*(p+2)/2*beta2**4/w**2))
        sigma2 = np.log1p(var/mean**2)
        out["HZ"].append(dict(statistic=hz, p=stats.lognorm.sf(hz,np.sqrt(sigma2),scale=mean*np.exp(-sigma2/2))))
    return out


def example(name):
    with (HERE / f"{name}.csv").open(newline="") as stream:
        rows = list(csv.DictReader(stream))
    two = "B" in rows[0]
    keys = [(a,b) for a in ("A1","A2","A3") for b in (("B1","B2") if two else ("",))]
    cell = np.array([keys.index((r["A"],r.get("B",""))) for r in rows])
    counts = np.bincount(cell)
    y = np.array([[float(r[c]) for c in ("T1","T2","T3") if c in r] if name == "repeated"
                  else [float(r["Y1"]), float(r["Y2"])] for r in rows])
    raw = y
    y = np.diff(y,axis=1) if name == "repeated" else y
    means = np.array([y[cell==k].mean(axis=0) for k in range(len(keys))])
    residuals = y-means[cell]
    e = residuals.T @ residuals
    v = len(rows)-len(keys)
    unit = np.eye(len(keys))
    a = unit.reshape(3,-1,len(keys)).mean(axis=1)
    b = unit.reshape(3,-1,len(keys)).mean(axis=0)
    terms = {"A":a[1:]-a[0]}
    if two:
        terms["B"] = b[1:]-b[0]
        terms["A:B"] = np.array([unit[2*i+1]-unit[2*i]-unit[1]+unit[0] for i in (1,2)])
    if name == "repeated":
        # An alternative basis on the same within-subject contrast space.
        transform = np.array([[1., 1.], [1., -1.]])
        assert np.linalg.matrix_rank(transform) == 2
        terms["Occasion"] = unit.mean(axis=0,keepdims=True)
    if two:
        for j in range(2):
            terms[f"A within B{j+1}"] = unit[j+2::2]-unit[j]
        for i in range(3):
            terms[f"B within A{i+1}"] = unit[2*i+1:2*i+2]-unit[2*i]
    result = dict(N=len(rows), v=v, E=e.tolist(), terms={})
    if name == "unbalanced":
        result["diagnostics"] = diagnostic_report(y, cell, counts)
    if name == "repeated":
        result["report"] = repeated_report(raw, cell, counts, unit, a, v)
        for shift in (-57e12, 57e12):
            assert result["report"] == repeated_report(raw + shift, cell, counts, unit, a, v)
    if two:
        a_indicator = np.eye(3)[[("A1","A2","A3").index(r["A"]) for r in rows]][:,1:]
        b_indicator = np.array([[float(r["B"] == "B2")] for r in rows])
        one = np.ones((len(rows),1))
        first = np.column_stack((one,a_indicator,b_indicator))
        second = np.column_stack((one,b_indicator,a_indicator))
        sequential = linalg.qr(first, mode="economic")[0].T @ y
        reverse = linalg.qr(second, mode="economic")[0].T @ y
        result["typeI"] = dict(A=criteria(sequential[1:3].T@sequential[1:3],e,2,v),
                               B=criteria(sequential[3:4].T@sequential[3:4],e,1,v))
        result["typeII"] = dict(A=criteria(reverse[2:4].T@reverse[2:4],e,2,v),
                                B=result["typeI"]["B"])
    for key,l in terms.items():
        d = l@means
        h = d.T@linalg.solve((l/counts)@l.T,d,assume_a="pos")
        result["terms"][key] = criteria(h,e,len(l),v)
        if name == "repeated":
            rotated = criteria(transform.T@h@transform, transform.T@e@transform, len(l), v)
            np.testing.assert_allclose(rotated["roots"], result["terms"][key]["roots"], atol=1e-10, rtol=1e-10)
    if two:
        result["typeI"]["A:B"] = result["terms"]["A:B"]
        result["typeII"]["A:B"] = result["terms"]["A:B"]

    try:
        from statsmodels.multivariate.manova import MANOVA
    except ImportError:
        pass
    else:
        import statsmodels
        checks = MANOVA(y, unit[cell]).mv_test([(key, l) for key,l in terms.items()])
        result["statsmodelsVersion"] = statsmodels.__version__
        result["statsmodels"] = {}
        for key in terms:
            display = checks.results[key]["stat"].astype(float)
            positions = result["terms"][key]["statistic"]
            np.testing.assert_allclose(display["Value"], [positions[1], positions[0], positions[2], positions[3]], atol=1e-10, rtol=1e-10)
            result["statsmodels"][key] = display.to_dict(orient="index")
    families = {"A margins":[a[i]-a[j] for i,j in combinations(range(3),2)]}
    if two:
        families["A within B"] = [unit[2*i+k]-unit[2*j+k] for k in range(2) for i,j in combinations(range(3),2)]
        families["B within A"] = [unit[2*i]-unit[2*i+1] for i in range(3)]
        planned = planned_weights(keys)
        families["Planned"] = list(planned.values())
        families["Automatic interaction"] = list(terms["A:B"])
        observed = np.array([np.average(unit[2*i:2*i+2],axis=0,weights=counts[2*i:2*i+2]) for i in range(3)])
        families["Observed A margins"] = [observed[i]-observed[j] for i,j in combinations(range(3),2)]
    result["families"] = {}
    p = e.shape[0]
    for key,weights in families.items():
        m = len(weights)
        out = []
        for l in weights:
            d = l@means
            c = sum(l*l/counts)
            se = np.sqrt(c*np.diag(e)/v)
            t2 = v*d@linalg.solve(e,d,assume_a="pos")/c
            f = t2*(v-p+1)/(v*p)
            h = np.sqrt(stats.f.isf(.05/m,p,v-p+1)*v*p/(v-p+1))*se
            bonf = stats.t.isf(.05/(2*m*p),v)*se
            out.append(dict(weights=l.tolist(), difference=d.tolist(), c=c, T2=t2, F=f,
                            p=stats.f.sf(f,p,v-p+1), hotelling=np.array([d-h,d+h]).tolist(),
                            bonferroni=np.array([d-bonf,d+bonf]).tolist()))
        order = sorted(range(m),key=lambda i:out[i]["p"])
        adjusted = 0
        for rank,i in enumerate(order):
            adjusted = min(1,max(adjusted,(m-rank)*out[i]["p"]))
            out[i]["Holm"] = adjusted
        if key == "Planned":
            for label, comparison in zip(planned, out, strict=True):
                comparison["label"] = label
        result["families"][key] = out
    return result


if __name__ == "__main__":
    print(json.dumps({"versions": [sys.version.split()[0], np.__version__, scipy.__version__],
                      **{name: example(name) for name in ("one","two","unbalanced","repeated")}}, indent=2))
