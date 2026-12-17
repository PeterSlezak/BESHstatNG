# Independent separate-medians Theil-Sen fit and Sen rank comparison.
fit <- function(x, y, expected, expected_limits, alpha = .05) {
  pairs <- combn(seq_along(x), 2)
  dx <- x[pairs[2, ]] - x[pairs[1, ]]
  dy <- y[pairs[2, ]] - y[pairs[1, ]]
  slopes <- sort(dy[dx != 0] / dx[dx != 0])
  slope <- median(slopes)
  intercept <- median(y) - slope * median(x)
  stopifnot(isTRUE(all.equal(c(slope, intercept), expected)))
  correction <- function(v) {
    t <- as.numeric(table(v))
    sum(t * (t - 1) * (2 * t + 5))
  }
  n <- length(x)
  variance <- (n * (n-1) * (2*n+5) - correction(x) - correction(y)) / 18
  spread <- qnorm(alpha / 2, lower.tail = FALSE) * sqrt(variance)
  m <- length(slopes)
  ranks <- c(max(1, round((m - spread) / 2)), min(m, 1 + round((m + spread) / 2)))
  stopifnot(isTRUE(all.equal(slopes[ranks], expected_limits)))
  print(slopes)
  print(c(slope = slope, intercept = intercept, x_ties = sum(dx == 0), slopes = m))
  print(rbind(ranks, limits = slopes[ranks]))
  print(cbind(x = range(x), fitted = intercept + slope * range(x)))
}
fit(c(1, 1, 2, 3, 3, 4), c(1, 2, 2, 4, 4, 3), c(1, 0), c(-1, 2))
fit(c(1, 1, 2, 3, 5, 8), c(2, 4, 4, 7, 9, 16), c(71/40, 17/16), c(1, 5/2))
fit(1:10, c(2, 5, 4, 11, 7, 13, 16, 14, 22, 18), c(2, 1), c(5/4, 3))
