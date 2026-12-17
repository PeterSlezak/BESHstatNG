# R >= 4.1. Independent worksheet examples using stats::glm.
hand <- data.frame(Y = c(0, 1, 2, 1, 2, 3), X = rep(0:1, each = 3))
h <- glm(Y ~ X, data = hand, family = poisson(link = "log"), control = glm.control(epsilon = 1e-13))
stopifnot(isTRUE(all.equal(unname(coef(h)), c(0, log(2)), tolerance = 1e-8)))
stopifnot(isTRUE(all.equal(unname(vcov(h)), matrix(c(1/3, -1/3, -1/3, 1/2), 2), tolerance = 1e-8)))
stopifnot(abs(sum(residuals(h, type = "pearson")^2) - 3) < 1e-8)
print(summary(h))

controls <- data.frame(Y = c(1, 4, 3, 7), LogExposure = log(c(1, 2, 1, 4)), Weight = 1:4)
u <- glm(Y ~ 1 + offset(LogExposure), data = controls, family = poisson())
w <- glm(Y ~ 1 + offset(LogExposure), data = controls, weights = Weight, family = poisson())
stopifnot(abs(exp(coef(u)) - 15/8) < 1e-8, abs(exp(coef(w)) - 46/24) < 1e-8)

worksheet <- data.frame(Y = c(1, 4, 3, 7, 5, 4, 11, 8), X = 0:7,
                        LogExposure = log(c(1, 2, 1, 4, 2, 1, 3, 2)),
                        Weight = c(1, 2, 3, 4, 2, 1, 1, 3))
b <- glm(Y ~ X + offset(LogExposure), data = worksheet, weights = Weight, family = poisson())
s <- glm(Y ~ X + offset(LogExposure + 0.75), data = worksheet, weights = Weight, family = poisson())
stopifnot(max(abs(fitted(b) - fitted(s))) < 1e-8)
stopifnot(abs(coef(b)[[1]] - coef(s)[[1]] - 0.75) < 1e-8)
print(coef(b))
print(vcov(b))
print(fitted(b))
cat("Native descriptive unweighted log likelihood:", sum(dpois(worksheet$Y, fitted(b), log = TRUE)), "\n")
cat("R weighted log mass (independent contrast):", as.numeric(logLik(b)), "\n")

# Corrected unit-weight reporting control. R's weighted log mass printed above
# is an independent contrast; the add-in does not publish it as GLM inference.
strong <- glm(c(0, 1, 2, 90, 100, 110) ~ rep(0:1, each = 3), family = poisson())
lr <- strong$null.deviance - deviance(strong)
tail <- pchisq(lr, df = 1, lower.tail = FALSE)
stopifnot(abs(tail / 5.0652394370094e-86 - 1) < 1e-10)
cat("Direct chi-square survival", format(tail, digits = 16, scientific = TRUE), "\n")
singleton <- glm(c(1, 2, 4, 0, 3) ~ c(0, 0, 0, 0, 1), family = poisson())
stopifnot(abs(hatvalues(singleton)[[5]] - 1) < 1e-14)
cat("Singleton row has unit leverage; dependent influence is undefined.\n")
