"""Reproduce the Help linear fit and delete-one influence calculations."""
from math import isclose

x, y = [0, 1, 2, 3], [1, 4, 4, 7]


def fit(xs, ys):
    a, b = sum(xs)/len(xs), sum(ys)/len(ys)
    slope = sum((u-a)*(v-b) for u, v in zip(xs, ys))/sum((u-a)**2 for u in xs)
    return b-a*slope, slope


intercept, slope = fit(x, y)
fitted = [intercept+slope*u for u in x]
residuals = [observed-expected for observed, expected in zip(y, fitted)]
xbar = sum(x)/len(x)
leverage = [1/len(x)+(u-xbar)**2/sum((v-xbar)**2 for v in x) for u in x]
mse = sum(r*r for r in residuals)/(len(x)-2)
influence = []
for i in range(len(x)):
    reduced = fit(x[:i]+x[i+1:], y[:i]+y[i+1:])
    influence.append(sum((v-reduced[0]-reduced[1]*u)**2 for u,v in zip(x,fitted))/(2*mse))
assert isclose(sum(leverage),2)
assert abs(sum(residuals)) < 1e-14
assert abs(sum(u*r for u,r in zip(x,residuals))) < 1e-14
print("fitted", fitted)
print("residuals", residuals)
print("leverage", leverage)
print("Cook distances", influence)
print("predictions", [intercept+slope*u for u in (4,5)])
