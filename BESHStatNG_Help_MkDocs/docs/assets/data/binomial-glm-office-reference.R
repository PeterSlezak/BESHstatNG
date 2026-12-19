# Verify the Office Binomial GLM example with base R.

group <- factor(rep(c("A", "B", "C"), each = 4), levels = c("A", "B", "C"))
y <- c(0, 0, 0, 1, 0, 0, 1, 1, 0, 1, 1, 1)
data <- data.frame(y, group)
control <- glm.control(epsilon = 1e-12)
primary <- glm(y ~ group, data, family = binomial(link = "logit"),
               contrasts = list(group = "contr.treatment"), control = control)

equal <- function(actual, expected, tolerance = 1e-7) {
    stopifnot(isTRUE(all.equal(unname(actual), unname(expected), tolerance = tolerance)))
}

comparison <- function(fit, vector, alpha = 0.05) {
    estimate <- sum(vector * coef(fit))
    variance <- drop(t(vector) %*% vcov(fit) %*% vector)
    se <- sqrt(variance)
    z <- estimate / se
    limits <- estimate + c(-1, 1) * qnorm(1 - alpha / 2) * se
    c(estimate = estimate, variance = variance, se = se, z = z,
      p = 2 * pnorm(-abs(z)), lower = limits[1], upper = limits[2])
}

expected_covariance <- matrix(c(4, -4, -4, -4, 7, 4, -4, 4, 8), 3) / 3
expected_probabilities <- rep(c(0.25, 0.5, 0.75), each = 4)
equal(coef(primary), log(c(1 / 3, 3, 9)))
equal(vcov(primary), expected_covariance)
equal(fitted(primary), expected_probabilities)
forward <- comparison(primary, c(0, -1, 1))
reverse <- comparison(primary, c(0, 1, -1))
equal(forward[1:3], c(log(3), 7 / 3, sqrt(7 / 3)))
equal(exp(reverse[6:7]), 1 / rev(exp(forward[6:7])))
data$rebased <- relevel(group, ref = "B")
rebased <- glm(y ~ rebased, data, family = binomial(link = "logit"),
               contrasts = list(rebased = "contr.treatment"), control = control)
equal(fitted(rebased), fitted(primary))
groups_only <- glm(y ~ 0 + group, data, family = binomial(link = "logit"), control = control)
equal(exp(coef(groups_only)), c(1 / 3, 1, 3))
equal(mean((y - fitted(primary))^2), 5 / 24)
# Use the exact theoretical probabilities for the deterministic tie check.
stopifnot(identical(as.integer(table(y, expected_probabilities >= 0.5)), c(3L, 1L, 3L, 5L)))

# The offset is additive on the Probit scale. Weights multiply the Bernoulli
# log likelihood contributions, and fractional weights can trigger R's
# noninteger-success warning. They never define a separate trials input here.
events <- c(1, 3, 2, 4, 4, 5)
weighted_data <- data.frame(
    y = as.numeric(unlist(lapply(events, function(count) seq_len(6) <= count))),
    group = factor(rep(c("A", "B", "C"), each = 12), levels = c("A", "B", "C")),
    x = rep(rep(c(-1, 1), each = 6), 3),
    fixed_offset = rep(c(0.1, -0.15, 0.08, 0, 0.11, -0.3), 6),
    prior_weight = rep(c(1, 1.5, 0.8, 1.25, 2, 0.6), 6)
)
weighted <- glm(y ~ x * group + offset(fixed_offset), weighted_data, weights = prior_weight,
                contrasts = list(group = "contr.treatment"),
                family = binomial(link = "probit"), control = control)
new_data <- data.frame(x = 0.25, group = factor("C", levels = levels(group)), fixed_offset = 0.1)
new_prob <- predict(weighted, new_data, type = "response")
equal(new_prob, pnorm(predict(weighted, new_data, type = "link")))
stopifnot(all(is.finite(vcov(weighted))), all(fitted(weighted) > 0 & fitted(weighted) < 1))

cat("Logit coefficients\n")
print(coef(primary))
cat("Covariance\n")
print(vcov(primary))
cat("C versus B odds ratio and 95% limits\n")
print(exp(forward[c("estimate", "lower", "upper")]))
cat("Unweighted Brier score", mean((y - fitted(primary))^2), "\n")
cat("Weighted Probit coefficients\n")
print(coef(weighted)[c("(Intercept)", "groupB", "groupC", "x", "x:groupB", "x:groupC")])
cat("Weighted Probit physical residual df", df.residual(weighted), "\n")
cat("Weighted Probit new event probability", new_prob, "\n")
