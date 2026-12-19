# Reproduce the two Office Gamma GLM controls and a weighted-offset example.
# Base R is sufficient. Fit prior weights enter the Pearson numerator, while
# the denominator counts physical residual degrees of freedom.

check <- function(value, expected, tolerance = 1e-7) {
    stopifnot(isTRUE(all.equal(unname(value), unname(expected), tolerance = tolerance)))
}

verify <- function(d, formula, link) {
    fit <- glm(formula, data = d, weights = Weight, offset = Offset,
               family = Gamma(link), control = glm.control(epsilon = 1e-12, maxit = 100))
    stopifnot(fit$converged)
    mu <- fitted(fit)
    t <- (d$Y - mu) / mu
    unit_dev <- 2 * ifelse(abs(t) < 1e-4,
                           t^2 * (1/2 - t/3 + t^2/4 - t^3/5),
                           t - log1p(t))
    phi <- sum(d$Weight * t^2) / df.residual(fit)
    reporting_scale <- sum(t^2) / df.residual(fit)
    X <- model.matrix(fit)
    work <- d$Weight * (fit$family$mu.eta(predict(fit, type = "link")) / mu)^2
    covariance <- phi * solve(crossprod(X, work * X))
    # R may retain working weights from the previous iterate in its summary.
    check(summary(fit)$dispersion, phi, 2e-6)
    check(vcov(fit), covariance, 2e-6)
    list(fit = fit, mu = mu, dev = unit_dev, phi = phi,
         reporting_scale = reporting_scale, covariance = covariance)
}

hand <- data.frame(X = rep(0:1, each = 3), Y = c(1,2,3,2,4,6),
                   Weight = 1, Offset = 0)
for (link in c("inverse", "log")) {
    r <- verify(hand, Y ~ X, link)
    beta <- if (link == "inverse") c(1/2,-1/4) else rep(log(2), 2)
    covariance <- if (link == "inverse") matrix(c(1/48,-1/48,-1/48,5/192), 2)
                  else matrix(c(1/12,-1/12,-1/12,1/6), 2)
    new_eta <- drop(c(1, 0.5) %*% coef(r$fit))
    prediction <- r$fit$family$linkinv(new_eta)
    check(r$mu, rep(c(2, 4), each = 3))
    check(coef(r$fit), beta)
    check(r$covariance, covariance)
    check(c(r$phi, r$reporting_scale, sum(r$dev)), c(0.25, 0.25, 4*log(4/3)))
    check(prediction, if (link == "inverse") 8/3 else sqrt(8))
    cat(link, "coefficients", coef(r$fit), "deviance", sum(r$dev),
        "coefficient dispersion", r$phi, "new mean", prediction, "\n")
}

r <- verify(data.frame(Y = c(1,2,4), Weight = c(2,1,1), Offset = 0), Y ~ 1, "log")
check(r$mu, rep(2, 3))
check(c(r$phi, r$reporting_scale, r$covariance[1,1]), c(0.75, 0.625, 0.1875))
cat(sprintf("Weighted hand control: coefficient dispersion %.7f; reporting scale %.7f; covariance %.7f\n",
            r$phi, r$reporting_scale, r$covariance[1,1]))

i <- 0:23
d <- data.frame(Group = factor(ifelse(i < 12, "A", "B"), levels = c("A", "B")),
                X = ((i %% 12) - 5) / 5,
                Offset = (i %% 3 - 1) / 15,
                Weight = 1 + (i %% 4) / 3)
d$Y <- exp(1 + .3*d$X - .2*(d$Group == "B") + d$Offset) * (1 + .1*(i %% 5 - 2))
r <- verify(d, Y ~ X + Group, "log")
new_mean <- exp(sum(c(1, .2, 1) * coef(r$fit)) + .1)
cat(sprintf("Weighted offset example with reference A: new mean %.7f, coefficient dispersion %.7f, reporting scale %.7f\n",
            new_mean, r$phi, r$reporting_scale))
