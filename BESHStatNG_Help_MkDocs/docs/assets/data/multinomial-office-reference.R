# Independent intercept-only multinomial example. The last class is the baseline.
counts <- c(12, 18, 30)
p <- counts / sum(counts)
nonbaseline <- seq_len(length(counts) - 1L)
information <- sum(counts) * (diag(p[nonbaseline]) - tcrossprod(p[nonbaseline]))
print(list(probabilities = p, coefficients = log(p[nonbaseline] / tail(p, 1)),
           covariance = solve(information), log_likelihood = sum(counts * log(p))))
