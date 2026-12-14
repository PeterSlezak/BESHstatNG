args <- commandArgs(trailingOnly = TRUE)
path <- if (length(args)) args[1] else "worked-pairs.csv"
examples <- read.csv(path)
for (kind in unique(examples$case)) {
  d <- examples[examples$case == kind, ]
  test <- cor.test(d$x, d$y, method = "spearman", exact = FALSE)
  cat(kind, "rho", format(test$estimate, digits = 16),
      "t p", format(test$p.value, digits = 16), "\n")
  for (alpha in c(.05, .10)) {
    ci <- tanh(atanh(test$estimate) + c(-1, 1) *
               qnorm(1 - alpha / 2) / sqrt(nrow(d) - 3))
    cat("alpha", alpha, "Fisher CI", format(ci, digits = 16), "\n")
  }
}
