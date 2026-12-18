"""Independent intercept-only lower-tail cumulative logit example."""
from itertools import accumulate
from math import log

counts = [8, 12, 16, 4]
total = sum(counts)
probabilities = [count / total for count in counts]
cumulative = [count / total for count in list(accumulate(counts))[:-1]]
thresholds = [log(p / (1 - p)) for p in cumulative]
covariance = [[(min(a, b) - a * b) / (total * a * (1 - a) * b * (1 - b))
               for b in cumulative] for a in cumulative]
likelihood = sum(n * log(p) for n, p in zip(counts, probabilities))
for name, value in [('probabilities', probabilities), ('thresholds', thresholds),
                    ('covariance', covariance), ('log_likelihood', likelihood)]:
    print(name, value)
