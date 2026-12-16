# Base R example. Each row is an aligned pair, with test minus reference.
options(digits = 16)
alpha <- 0.05
loa_multiplier <- 1.96

agreement <- function(d, s = sd(d)) {
  bias <- mean(d)
  c(Bias = bias, Lower = bias - loa_multiplier * s, Upper = bias + loa_multiplier * s)
}

intervals <- function(point, standard_error, df) {
  half <- qt(1 - alpha / 2, df) * standard_error
  cbind(Estimate = point, SE = standard_error, Lower = point - half, Upper = point + half)
}

repeated <- function(data) {
  differences <- data$test - data$reference
  blocks <- split(differences, trimws(data$id))
  eligible <- blocks[lengths(blocks) >= 2]
  stopifnot(length(eligible) >= 2)
  within_df <- sum(lengths(eligible) - 1)
  within_ss <- sum(vapply(eligible, function(values) sum((values - mean(values))^2), numeric(1)))
  within_sd <- sqrt(within_ss / within_df)
  list(
    estimates = agreement(differences, within_sd),
    within_sd = within_sd,
    between_mean_sd = sd(vapply(eligible, mean, numeric(1))),
    pairs = nrow(data),
    subjects = length(eligible),
    within_df = within_df
  )
}

compare <- function(actual, expected) {
  stopifnot(isTRUE(all.equal(unname(actual), expected, tolerance = 2e-10)))
}

simple <- data.frame(reference = c(8,10,12,15,20), test = c(11,9,16,17,25))
d <- simple$test - simple$reference
n <- length(d)
s <- sd(d)
ordinary_point <- agreement(d)
limits_se <- s * sqrt(1/n + loa_multiplier^2 / (2*(n-1)))
ordinary <- intervals(ordinary_point, c(s/sqrt(n), limits_se, limits_se), n-1)
compare(ordinary_point, c(2.6, -1.912258857822764, 7.112258857822764))
compare(ordinary["Bias", "Lower"], -0.2585251909870232)
compare(ordinary["Upper", "Upper"], 12.38389394342881)

balanced <- data.frame(
  reference = c(10,20,30,40,50,60), test = c(9,21,39,51,69,81),
  id = rep(c("A", "B", "C"), each = 2)
)
balanced_point <- repeated(balanced)
compare(balanced_point$estimates, c(10, 7.228141417748734, 12.771858582251266))
compare(balanced_point$within_sd, sqrt(2))
compare(balanced_point$between_mean_sd, 10)
stopifnot(balanced_point$within_df == 3, balanced_point$subjects == 3)
ids <- unique(balanced$id)
leave_out <- sapply(ids, function(omitted) repeated(balanced[balanced$id != omitted, ])$estimates)
jackknife_se <- apply(leave_out, 1, sd) * (length(ids) - 1) / sqrt(length(ids))
repeated_ci <- intervals(balanced_point$estimates, jackknife_se, length(ids) - 1)
compare(jackknife_se["Bias"], sqrt(100/3))
compare(repeated_ci["Bias", "Lower"], -14.841377117503324)

print(R.version.string)
print(ordinary)
print(repeated_ci)
print(balanced_point)

cluster_bias <- function(blocks) {
  g <- length(blocks)
  n <- sum(lengths(blocks))
  estimate <- sum(vapply(blocks, sum, numeric(1))) / n
  score <- vapply(blocks, sum, numeric(1)) - lengths(blocks) * estimate
  standard_error <- sqrt(g / (g - 1) * sum(score^2)) / n
  intervals(c(Bias = estimate), standard_error, g - 1)
}

balanced_analytical <- cluster_bias(list(c(-1, 1), c(9, 11), c(19, 21)))
unequal_analytical <- cluster_bias(list(c(2, 6, 8), c(1, 1, 1), c(4, 5), 16))
compare(balanced_analytical["Bias", "SE"], 5.773502691896258)
compare(unequal_analytical["Bias", "Estimate"], 44 / 9)
compare(unequal_analytical["Bias", "SE"], 2.0765221687791553)
print(balanced_analytical)
print(unequal_analytical)
cat("Repeated analytical intervals for the within-subject limits are unavailable\n")
