# Run: Rscript normality.R normality.csv
# Requires the nortest package. Install it separately in your R environment.
args <- commandArgs(trailingOnly = TRUE)
path <- if (length(args)) args[1] else "normality.csv"
groups <- if (identical(path, "--acceptance")) {
  list(regular = 1:10, last16 = c(1:9, 16), last18 = c(1:9, 18),
       last30 = c(1:9, 30), last1000 = c(1:19, 1000))
} else {
  read.csv(path, check.names = FALSE)
}
cat(R.version.string, "\n")
cat("nortest", as.character(packageVersion("nortest")), "\n")
for (name in names(groups)) {
  sample <- groups[[name]]
  sf <- nortest::sf.test(sample)
  cvm <- nortest::cvm.test(sample)
  limit <- (1 + 0.5 / length(sample)) * cvm$statistic >= 1.1
  cvm_result <- if (limit) {
    sprintf("p < 7.37e-10 (approximation limit). nortest returned the sentinel %.3g", cvm$p.value)
  } else {
    sprintf("CvM p = %.16g", cvm$p.value)
  }
  cat(sprintf("%s: W' = %.16g, SF p = %.16g, W² = %.16g, %s\n",
              name, sf$statistic, sf$p.value, cvm$statistic, cvm_result))
}
