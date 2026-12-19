# Fit the worked Office ZIP examples by direct observed likelihood in base R.
worked_data <- function() {
    y <- c(0,0,0,0,1,1,1,2,2,2,3,4,
           0,0,0,0,0,0,0,1,1,2,2,3,
           0,0,1,2,2,3,3,4,4,5,5,6,
           0,0,0,0,0,0,1,2,3,4,5,6)
    x <- cbind(1, rep(c(-1, -1, 1, 1), each = 12))
    z <- cbind(1, rep(c(-1, 1, -1, 1), each = 12))
    list(y = y, x = x, z = z, offset = rep(c(-0.15, 0.15), length(y) / 2))
}

observed <- function(params, data) {
    with(data, {
        count_eta <- drop(x %*% params[seq_len(ncol(x))]) + offset
        zero_eta <- drop(z %*% params[ncol(x) + seq_len(ncol(z))])
        lambda <- exp(count_eta)
        pi <- plogis(zero_eta)
        log_pi <- plogis(zero_eta, log.p = TRUE)
        log_one_minus_pi <- plogis(zero_eta, lower.tail = FALSE, log.p = TRUE)
        adjustment <- pmax(log_pi, log_one_minus_pi - lambda)
        log_zero <- adjustment + log(exp(log_pi - adjustment) + exp(log_one_minus_pi - lambda - adjustment))
        mass <- ifelse(y == 0, log_zero, log_one_minus_pi - lambda + y * count_eta - lgamma(y + 1))
        responsibility <- ifelse(y == 0, exp(log_pi - log_zero), 0)
        score <- c(crossprod(x, (1 - responsibility) * (y - lambda)), crossprod(z, responsibility - pi))
        list(logLikelihood = sum(mass), score = score, lambda = lambda, pi = pi,
             totalZeroProbability = exp(log_zero), responsibility = responsibility)
    })
}

write_result <- function(name, params, data) {
    fit <- observed(params, data)
    n <- length(data$y)
    k <- length(params)
    marginal_mean <- (1 - fit$pi[1]) * fit$lambda[1]
    variance <- marginal_mean * (1 + fit$pi[1] * fit$lambda[1])
    values <- c(setNames(params, paste0("coefficient", seq_along(params))),
                logLikelihood = fit$logLikelihood, aic = -2 * fit$logLikelihood + 2 * k,
                aicc = -2 * fit$logLikelihood + 2 * k + 2 * k * (k + 1) / (n - k - 1),
                bic = -2 * fit$logLikelihood + k * log(n), countMean = fit$lambda[1],
                structuralZeroProbability = fit$pi[1], marginalMean = marginal_mean,
                totalZeroProbability = fit$totalZeroProbability[1], responsibility = fit$responsibility[1],
                pearsonResidual = (data$y[1] - marginal_mean) / sqrt(variance))
    for (quantity in names(values)) {
        cat(name, quantity, sprintf("%.16g", values[[quantity]]), sep = "\t")
        cat("\n")
    }
}

worked <- worked_data()
objective <- function(p) -observed(p, worked)$logLikelihood
gradient <- function(p) -observed(p, worked)$score
fit <- optim(c(0.7, 0.3, -0.8, 0.5), objective, gradient, method = "BFGS", control = list(reltol = 1e-14))
stopifnot(fit$convergence == 0)
refined <- fit$par - drop(solve(optimHess(fit$par, objective, gradient), gradient(fit$par)))
stopifnot(max(abs(gradient(refined))) < 1e-8)
write_result("worked", refined, worked)

y <- c(0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3, 3)
lambda <- uniroot(function(lambda) lambda / -expm1(-lambda) - 2, c(1, 2), tol = 1e-14)$root
pi <- 1 - 1 / lambda
ones <- matrix(1, length(y), 1)
write_result("interceptOnly", c(log(lambda), qlogis(pi)), list(y = y, x = ones, z = ones, offset = rep(0, length(y))))
