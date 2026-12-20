# Work the two-arm, two-visit MMRM control from its balanced observations.
control <- rbind(c(1, 2), c(2, 5), c(4, 5), c(5, 8))
active <- rbind(c(2, 5), c(3, 8), c(5, 8), c(6, 11))
if ("--tsv" %in% commandArgs(trailingOnly = TRUE)) {
  cat("ID\tArm\tVisit\tY\n")
  for (arm in c("Control", "Active")) {
    group <- if (arm == "Control") control else active
    for (i in seq_len(nrow(group))) {
      for (visit in 0:1) cat(sprintf("%s%d\t%s\t%d\t%g\n", substr(arm, 1, 1), i, arm, visit, group[i, visit + 1]))
    }
  }
  quit(save = "no")
}

emit <- function(label, ...) {
  fields <- list(...)
  formatted <- vapply(fields, function(x) paste(sprintf("%.12g", x), collapse = ","), character(1))
  cat(label, paste(paste0(names(fields), "=", formatted), collapse = " "), "\n", sep = " ")
}

subjects_per_arm <- nrow(control)
means <- c(colMeans(control), colMeans(active))
residuals <- rbind(sweep(control, 2, means[1:2]), sweep(active, 2, means[3:4]))
cross_products <- crossprod(residuals)
reml_divisor <- 2 * (subjects_per_arm - 1)
residual_df <- length(control) + length(active) - length(means)

contrast <- function(label, weights, divisor) {
  covariance <- kronecker(diag(2), cross_products / divisor / subjects_per_arm)
  estimate <- sum(weights * means)
  variance <- drop(weights %*% covariance %*% weights)
  se <- sqrt(variance)
  statistic <- estimate / se
  margin <- qt(.975, residual_df) * se
  emit(label, estimate = estimate, variance = variance, se = se, statistic = statistic,
       df = residual_df, p = 2 * pt(-abs(statistic), residual_df),
       interval = estimate + c(-margin, margin))
}

adjust <- function(label, raw) {
  emit(label, raw = raw, bonferroni = p.adjust(raw, "bonferroni"), holm = p.adjust(raw, "holm"),
       sidak = -expm1(length(raw) * log1p(-raw)))
}

emit("fit", means = means, cross_products = cross_products,
     reml_covariance = cross_products / reml_divisor, ml_covariance = cross_products / (2 * subjects_per_arm))
contrasts <- list(baseline_difference = c(-1, 0, 1, 0), follow_up_difference = c(0, -1, 0, 1),
                  control_change = c(-1, 1, 0, 0), active_change = c(0, 0, -1, 1),
                  difference_in_change = c(1, -1, -1, 1), reversed_difference_in_change = c(-1, 1, 1, -1))
for (label in names(contrasts)) contrast(label, contrasts[[label]], reml_divisor)
contrast("ml_difference_in_change", contrasts$difference_in_change, 2 * subjects_per_arm)
adjust("four_p_values", c(.040, .010, .030, .002))
adjust("fitted_visit_family", 2 * pt(-c(1, 3) /
         sqrt(diag(cross_products) / reml_divisor * 2 / subjects_per_arm), residual_df))
