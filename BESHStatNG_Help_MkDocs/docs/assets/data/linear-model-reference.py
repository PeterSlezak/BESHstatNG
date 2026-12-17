import json
import platform
import numpy as np
import scipy
from scipy import stats

# Columns: response, factor A (1?3), factor B (1?2), independent covariate.
ROWS = [(9, 1, 1, -2), (12, 1, 1, 1), (10, 1, 1, 3), (12, 1, 2, -1),
        (16, 1, 2, 2), (13, 2, 1, 0), (12, 2, 1, 2), (15, 2, 2, -2),
        (18, 2, 2, 1), (20, 2, 2, 4), (19, 3, 1, -1), (18, 3, 1, 2),
        (20, 3, 2, -1), (23, 3, 2, 1), (28, 3, 2, 3), (25, 3, 2, 4)]


def reference(rows, reference_a=1, order=('A', 'B', 'A:B', 'X'), intercept=True, alpha=.05):
    y, a, b, x = np.asarray(rows, dtype=float).T
    A = np.column_stack([a == level for level in (1, 2, 3) if not intercept or level != reference_a])
    B = np.column_stack([b == level for level in (1, 2) if not intercept or level != 1])
    effects = {'A': A, 'B': B, 'A:B': (B[:, :, None] * A[:, None, :]).reshape(len(y), -1), 'X': x[:, None]}
    bases = {'A': {'A'}, 'B': {'B'}, 'A:B': {'A', 'B'}, 'X': {'X'}}
    one = [np.ones((len(y), 1))] if intercept else []

    def space(keys):
        matrices = one + [effects[key] for key in keys]
        return np.hstack(matrices) if matrices else np.empty((len(y), 0))

    def fit(keys):
        design = space(keys)
        coef, _, rank, _ = np.linalg.lstsq(design, y, rcond=None)
        e = y - design @ coef
        return e @ e, int(rank)

    X = space(order)
    q, r = np.linalg.qr(X)
    beta = np.linalg.solve(r, q.T @ y)
    fitted = X @ beta
    e = y - fitted
    sse = e @ e
    df = len(y) - X.shape[1]
    mse = sse / df
    inv = np.linalg.inv(r)
    covariance = mse * (inv @ inv.T)
    se = np.sqrt(np.diag(covariance))
    t = beta / se
    h = np.sum(q * q, axis=1)
    totals = ((y - np.mean(y) if intercept else y) ** 2).sum()
    overall_f = ((totals - sse) / (X.shape[1] - intercept)) / mse
    term_tests = {}
    for kind in (1, 2, 3):
        tests = []
        for i, key in enumerate(order):
            if kind == 1:
                large = list(order[:i + 1])
            elif kind == 2:
                large = [other for other in order if not bases[key] < bases[other]]
            else:
                large = list(order)
            small = [other for other in large if other != key]
            es, rs = fit(small)
            el, rl = fit(large)
            d = rl - rs
            ss = es - el
            f = ss / d / mse
            tests.append([key, d, ss, f, stats.f.sf(f, d, df)])
        term_tests[kind] = tests
    return dict(design=X.tolist(), y=y.tolist(), beta=beta.tolist(), se=se.tolist(), t=t.tolist(),
                p=(2 * stats.t.sf(abs(t), df)).tolist(), ci=np.column_stack([beta - stats.t.isf(alpha/2, df)*se,
                beta + stats.t.isf(alpha/2, df)*se]).tolist(), covariance=covariance.tolist(),
                sse=sse, df=df, total=totals, r_squared=1-sse/totals, f=overall_f,
                f_p=stats.f.sf(overall_f, X.shape[1]-intercept, df), tests=term_tests,
                diagnostics=np.column_stack((fitted, e, h, e/np.sqrt(mse*(1-h)),
                e**2*h/(X.shape[1]*mse*(1-h)**2), e/(1-h))).tolist())


if __name__ == '__main__':
    hand = [(y, 1, 1, x) for x, y in enumerate((1, 3, 4, 8, 9))]
    tail = reference([(1 + 2*x + (.01 if x % 2 == 0 else -.01), 1, 1, x) for x in range(20)], order=('X',))
    assert abs(tail['f_p'] / 1.33258798660923825e-56 - 1) < 1e-10
    print(json.dumps(dict(python=platform.python_version(), numpy=np.__version__, scipy=scipy.__version__,
        tiny_tail=dict(f=tail['f'], df1=1, df2=tail['df'], p=tail['f_p']),
        tolerances=dict(relative=2e-10, ordinary_absolute=2e-11, tail_relative=2e-8), rows=ROWS,
        hand=reference(hand, order=('X',)), no_intercept=reference(hand, order=('X',), intercept=False),
        factorial=reference(ROWS), ref3=reference(ROWS, reference_a=3, alpha=.1),
        reordered=reference(ROWS, order=('B', 'X', 'A', 'A:B'))), indent=2, allow_nan=False))
