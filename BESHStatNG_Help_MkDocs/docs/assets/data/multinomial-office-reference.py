"""Independent intercept-only multinomial example using the last class as baseline."""
from math import log

counts = [12, 18, 30]
probabilities = [count / sum(counts) for count in counts]
baseline = counts[-1]
coefficients = [log(count / baseline) for count in counts[:-1]]
covariance = [[(1 / counts[i] if i == j else 0) + 1 / baseline
               for j in range(len(coefficients))] for i in range(len(coefficients))]
likelihood = sum(n * log(p) for n, p in zip(counts, probabilities))
for name, value in [('probabilities', probabilities), ('coefficients', coefficients),
                    ('covariance', covariance), ('log_likelihood', likelihood)]:
    print(name, value)
