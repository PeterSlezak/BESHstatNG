# Deming regression reference with base R
# Run with Rscript --vanilla deming-regression.R
# X is reference; lambda is variance(X error) / variance(Y error).

deming <- function(x, y, lambda, intercept = TRUE) {
  center_x <- if (intercept) mean(x) else 0
  center_y <- if (intercept) mean(y) else 0
  whitened <- cbind((x - center_x) / sqrt(lambda), y - center_y)
  direction <- eigen(crossprod(whitened), symmetric = TRUE)$vectors[, 1L]
  if (abs(direction[1L]) < .Machine$double.eps) {
    stop("No identifiable finite slope")
  }
  slope <- direction[2L] / direction[1L] / sqrt(lambda)
  setNames(c(center_y - slope * center_x, slope), c("intercept", "slope"))
}

profile <- function(theta, x, y, sd_x, sd_y, fit_intercept) {
  sine <- sin(theta)
  cosine <- cos(theta)
  variance <- (sd_y * cosine)^2 + (sd_x * sine)^2
  deviation <- cosine * y - sine * x
  offset <- if (fit_intercept) weighted.mean(deviation, 1 / variance) else 0
  residual <- deviation - offset
  d_variance <- 2 * sine * cosine * (sd_x^2 - sd_y^2)
  d_deviation <- -sine * y - cosine * x
  c(objective = sum(residual^2 / variance),
    gradient = sum(2 * residual * d_deviation / variance -
                     residual^2 * d_variance / variance^2),
    offset = offset)
}

weighted <- function(x, y, sd_x, sd_y, fit_intercept = TRUE) {
  evaluate <- function(theta) profile(theta, x, y, sd_x, sd_y, fit_intercept)
  grid <- seq(-pi / 2, pi / 2, length.out = 1025)
  gradients <- vapply(grid, function(theta) evaluate(theta)[["gradient"]], numeric(1L))
  left <- which(head(gradients, -1) <= 0 & tail(gradients, -1) >= 0)
  roots <- vapply(left, function(i) {
    uniroot(function(theta) evaluate(theta)[["gradient"]], grid[c(i, i + 1L)],
            tol = 1e-14)$root
  }, numeric(1L))
  candidates <- c(-pi / 2, roots, pi / 2)
  objectives <- vapply(candidates, function(theta) evaluate(theta)[["objective"]], numeric(1L))
  theta <- candidates[which.min(objectives)]
  chosen <- evaluate(theta)
  c(intercept = chosen[["offset"]] / cos(theta), slope = tan(theta),
    objective = chosen[["objective"]], gradient = chosen[["gradient"]])
}

jackknife <- function(x, y, lambda, alpha = 0.05) {
  fit <- deming(x, y, lambda)
  n <- length(x)
  replicates <- vapply(seq_len(n), function(i) deming(x[-i], y[-i], lambda), numeric(2L))
  standard_error <- sqrt((n - 1) / n * rowSums((replicates - rowMeans(replicates))^2))
  half_width <- qt(1 - alpha / 2, df = n - 2) * standard_error
  cbind(estimate = fit, SE = standard_error, lower = fit - half_width, upper = fit + half_width)
}

analytical <- function(x, y, lambda, alpha = 0.05) {
  # Center the Jacobian to avoid subtracting two nearly equal information products.
  mean_x <- mean(x)
  mean_y <- mean(y)
  point <- deming(x - mean_x, y - mean_y, lambda)
  slope <- point[["slope"]]
  spread <- 1 / lambda + slope^2
  residual <- (y - mean_y) - point[["intercept"]] - slope * (x - mean_x)
  jacobian <- cbind(rep(-1 / sqrt(spread), length(x)),
                    -(x - mean_x) / sqrt(spread) - slope * residual / spread^(3/2))
  inv_r <- chol2inv(qr.R(qr(jacobian)))
  covariance <- sum(residual^2) / spread / (length(x) - 2) * inv_r
  transform <- matrix(c(1, -mean_x, 0, 1), nrow = 2L, byrow = TRUE)
  result <- c(intercept = mean_y + point[["intercept"]] - slope * mean_x, slope = slope)
  standard_error <- sqrt(diag(transform %*% covariance %*% t(transform)))
  half_width <- qt(1 - alpha / 2, df = length(x) - 2) * standard_error
  cbind(estimate = result, SE = standard_error, lower = result - half_width,
        upper = result + half_width)
}

options(digits = 16)
x <- c(1, 2, 4, 7, 9, 13, 16, 20)
y <- c(5, 4, 11, 12, 18, 22, 25, 31)
sd_x <- c(.3, .8, .6, .9, .4, 1.1, 1, 1.3)
sd_y <- c(.8, .3, 1.1, .6, 1.2, .9, 1.6, .6)
classical <- deming(x, y, 4)
pointwise <- weighted(x, y, sd_x, sd_y)
cv <- weighted(x, y, .07 * abs(x), .17 * abs(y))
decreasing <- deming(1:3, c(5, 3, 1), 1)
origin <- deming(1:3, c(3, 3, 6), 4, intercept = FALSE)
ordinary_ci <- analytical(x, y, 4)
offset_ci <- analytical(1e9 + x, y - 1e9, 4)
stopifnot(isTRUE(all.equal(unname(classical), c(3.1934010078610253, 1.4229554435709972),
                           tolerance = 3e-10)),
          abs(pointwise[["gradient"]]) < 2e-8, abs(cv[["gradient"]]) < 2e-8,
          isTRUE(all.equal(unname(decreasing), c(7, -2), tolerance = 3e-10)),
          abs(origin[["slope"]] - 1.9956432610136685) < 3e-10,
          abs(offset_ci["slope", "SE"] - ordinary_ci["slope", "SE"]) < 2e-12)

cat(R.version.string, "\n")
cat("Classical, error variance ratio 4\n")
print(classical)
cat("Paired delete-one intervals\n")
print(jackknife(x, y, 4))
cat("Linearized confidence intervals\n")
print(ordinary_ci)
cat("Slope interval after translating X by 1e9 and Y by -1e9\n")
print(offset_ci["slope", ])
cat("Known pointwise standard deviations\n")
print(pointwise)
cat("Observed magnitude CVs .07 and .17\n")
print(cv)
cat("Exactly decreasing line\n")
print(decreasing)
cat("Classical constrained through the origin\n")
print(origin)
