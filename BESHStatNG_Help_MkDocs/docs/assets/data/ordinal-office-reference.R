# Independent intercept-only lower-tail proportional-odds example.
counts <- c(8, 12, 16, 4)
p <- counts / sum(counts)
F <- head(cumsum(p), -1L)
cov_F <- (outer(F, F, pmin) - tcrossprod(F)) / sum(counts)
jacobian <- diag(1 / (F * (1 - F)))
print(list(probabilities = p, thresholds = qlogis(F),
           covariance = jacobian %*% cov_F %*% jacobian, log_likelihood = sum(counts * log(p))))
