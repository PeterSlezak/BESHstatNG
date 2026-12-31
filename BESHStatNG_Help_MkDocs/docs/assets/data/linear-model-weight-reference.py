import json
from pathlib import Path
import numpy as np
import scipy
from scipy.stats import t
import statsmodels
import statsmodels.api as sm

METHODS = ('Ordinary', 'Supplied', 'AbsoluteResidualSd', 'SquaredResidualVariance',
           'LogVariance', 'SquaredFittedResponse')
COVARIANCES = ('ModelBased', 'HC0', 'HC1', 'HC2', 'HC3')
x = np.arange(1., 11.)
y = np.array([5, 8, 7, 10, 14, 10, 18, 14, 24, 16], dtype=float)


def controls():
    z = np.array([1., 0, 3, 5, 2, 1, 4, 6, 8, 9])
    group = np.arange(10) % 2
    return {'small': (np.column_stack([np.ones(10), x]), y, x[:, None], 0.05),
            'distinct_z': (np.column_stack([np.ones(10), x, group, x * group]),
                           y, np.column_stack([(z + 1) * (1 - group), (z + 1) * group]), 0.1)}


def reference(X, y, Z, alpha, auxiliary_intercept):
    initial = sm.OLS(y, X).fit()
    e, f = initial.resid, initial.fittedvalues
    aux = {'AbsoluteResidualSd': np.abs(e), 'SquaredResidualVariance': e**2,
           'LogVariance': 2 * np.log(np.abs(e))}
    for method in METHODS:
        a = s = None
        if method in aux:
            intercept = auxiliary_intercept(method)
            az = np.column_stack([np.ones(len(y)), Z]) if intercept else Z
            auxiliary = sm.OLS(aux[method], az).fit()
            a, s = auxiliary.params, auxiliary.fittedvalues
        raw = {'Ordinary': lambda: np.ones(len(y)), 'Supplied': lambda: x.copy(),
               'AbsoluteResidualSd': lambda: 1 / s**2,
               'SquaredResidualVariance': lambda: 1 / s,
               'LogVariance': lambda: np.exp(-s), 'SquaredFittedResponse': lambda: 1 / f**2}[method]()
        if np.any(raw <= 0) or not np.all(np.isfinite(raw)):
            raise ValueError(method)
        scales = ('Original', 'MeanOne') if method != 'Ordinary' else ('Original',)
        for scale in scales:
            w = raw if scale == 'Original' else raw / np.mean(raw)
            model = sm.WLS(y, X, weights=w).fit()
            transformed = sm.OLS(np.sqrt(w) * y, np.sqrt(w)[:, None] * X).fit()
            q, _ = np.linalg.qr(np.sqrt(w)[:, None] * X)
            for cov in COVARIANCES:
                inference = model if cov == 'ModelBased' else transformed.get_robustcov_results(cov_type=cov, use_t=True)
                se = inference.bse
                statistic = model.params / se
                ci = model.params[:, None] + t.ppf(1-alpha/2, model.df_resid) * se[:, None] * [-1, 1]
                yield f'{method}.{scale}.{cov}', dict(
                    applied=w, raw=raw, auxiliary=a, auxiliary_fitted=s, initial_fit=f, initial_residual=e,
                    beta=model.params, residual=model.resid, fitted=model.fittedvalues, weighted_residual=model.wresid,
                    leverage=np.sum(q*q, axis=1), covariance=inference.cov_params(), se=se, t=statistic,
                    p=2*t.sf(np.abs(statistic), model.df_resid), ci=ci, df=model.df_resid,
                    sse=model.ssr, ssr=model.ess, sst=model.centered_tss, mse=model.mse_resid,
                    rmse=np.sqrt(model.mse_resid), r2=model.rsquared, f=model.fvalue)


def encode(value):
    if isinstance(value, np.ndarray):
        return value.tolist()
    raise TypeError(type(value))


if __name__ == '__main__':
    cases = {name: dict(reference(X, y, Z, alpha, lambda method: method == 'LogVariance'))
             for name, (X, y, Z, alpha) in controls().items()}
    result = dict(versions=dict(numpy=np.__version__, scipy=scipy.__version__, statsmodels=statsmodels.__version__),
                  error=dict(absolute=1e-10, relative=1e-9, small_positive_probability_relative=1e-9), cases=cases)
    print(json.dumps(result, indent=2, default=encode, allow_nan=False))
