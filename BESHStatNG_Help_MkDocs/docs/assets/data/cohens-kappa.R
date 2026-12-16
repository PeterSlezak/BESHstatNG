# Reproduce the ordinal weighted-kappa worked example with base R.
# Rows are rater 1 and columns are rater 2. Axis order is Low, Medium, High.
counts <- matrix(c(8, 1, 1, 2, 5, 1, 0, 3, 9), nrow = 3, byrow = TRUE)
alpha <- 0.05
size <- nrow(counts)
pairs <- sum(counts)
proportions <- counts / pairs
row_margins <- rowSums(proportions)
column_margins <- colSums(proportions)
distance <- abs(outer(seq_len(size), seq_len(size), "-")) / (size - 1)

summarize <- function(weights) {
    observed <- sum(weights * proportions)
    expected <- sum(weights * outer(row_margins, column_margins))
    kappa <- (observed - expected) / (1 - expected)
    expected_derivative <- outer(drop(weights %*% column_margins),
                                 drop(t(weights) %*% row_margins), "+")
    gradient <- weights / (1 - expected) +
                (observed - 1) * expected_derivative / (1 - expected)^2
    centered <- gradient - sum(proportions * gradient)
    standard_error <- sqrt(sum(proportions * centered^2) / pairs)
    critical <- qnorm(1 - alpha / 2)
    z <- kappa / standard_error
    c(observed = observed, expected = expected, kappa = kappa,
      se = standard_error,
      ci_lower = max(-1, kappa - critical * standard_error),
      ci_upper = min(1, kappa + critical * standard_error),
      z = z, two_sided_p = 2 * pnorm(abs(z), lower.tail = FALSE))
}

weights <- list(Unweighted = diag(size), Linear = 1 - distance, Quadratic = 1 - distance^2,
                CicchettiAllison = 1 - distance, FleissCohen = 1 - distance^2)
cat(sprintf("pairs=%d\n", pairs))
for (scheme in names(weights)) {
    result <- summarize(weights[[scheme]])
    cat(sprintf("%s.%s=%.17g", scheme, names(result), result), sep = "\n")
}
