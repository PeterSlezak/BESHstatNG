# Verify the Office NB2 worked example with base R and MASS, if available.
y <- c(0, 0, 1, 3, 6, 0, 1, 2, 7, 10)
x <- rep(c(0, 1), each = 5)
mu <- ave(y, x)
size_score <- function(theta) {
  sum(vapply(seq_along(y), function(i) {
    j <- seq_len(y[[i]]) - 1
    sum(1 / (theta + j)) - log1p(mu[[i]] / theta) +
      (mu[[i]] - y[[i]]) / (theta + mu[[i]])
  }, numeric(1)))
}
theta <- uniroot(size_score, interval = c(0.25, 4), tol = 1e-14)$root
alpha <- 1 / theta
X <- model.matrix(~ x)
beta <- c(log(mu[[1]]), log(mu[[6]] / mu[[1]]))
conditional_covariance <- solve(crossprod(X, X * (mu / (1 + alpha * mu))))
ll <- sum(dnbinom(y, size = theta, mu = mu, log = TRUE))
size_information <- sum(vapply(seq_along(y), function(i) {
  j <- seq_len(y[[i]]) - 1
  sum(1 / (theta + j)^2) - mu[[i]] / (theta * (theta + mu[[i]])) +
    (mu[[i]] - y[[i]]) / (theta + mu[[i]])^2
}, numeric(1)))
alpha_se <- 1 / (theta^2 * sqrt(size_information))
n <- length(y)
k <- length(beta) + 1
options(digits = 16)
print(R.version.string)
print(list(
  meanCoefficients = beta, fittedGroupMeans = unique(mu),
  theta = theta, alpha = alpha, alphaSeObserved = alpha_se,
  fullLogLikelihood = ll,
  poissonLimitLogLikelihood = sum(dpois(y, mu, log = TRUE)),
  profileSizeScore = size_score(theta),
  conditionalCoefficientCovariance = conditional_covariance,
  residualDf = n - length(beta),
  aic = -2 * ll + 2 * k, bic = -2 * ll + log(n) * k
))
if (requireNamespace("MASS", quietly = TRUE)) {
  mass <- MASS::glm.nb(y ~ x, link = log,
                       control = glm.control(epsilon = 1e-10, maxit = 100))
  stopifnot(
    max(abs(coef(mass) - beta)) < 1e-7,
    abs(mass$theta - theta) < 1e-7,
    abs(as.numeric(logLik(mass)) - ll) < 1e-8
  )
  print(list(MASS = as.character(packageVersion("MASS")), theta = mass$theta,
             fullLogLikelihood = as.numeric(logLik(mass))))
}
