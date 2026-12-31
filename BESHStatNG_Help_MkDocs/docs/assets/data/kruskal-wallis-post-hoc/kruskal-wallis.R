# Independent Kruskal–Wallis and all-pairs reference using base R.
options(digits = 17)
args <- commandArgs(trailingOnly = TRUE)
if (length(args) < 1L || length(args) > 3L) {
  stop("Usage: Rscript kruskal-wallis.R data.csv [alpha] [wide|long]")
}

input <- read.csv(args[[1L]], check.names = FALSE, na.strings = "")
alpha <- if (length(args) >= 2L) as.numeric(args[[2L]]) else 0.05
if (!is.finite(alpha) || alpha <= 0 || alpha >= 1) stop("alpha must be between zero and one")
arrangement <- if (length(args) == 3L) match.arg(args[[3L]], c("wide", "long")) else "wide"
if (arrangement == "long") {
  admitted <- complete.cases(input[c("Group", "Value")])
  values <- input$Value[admitted]
  ids <- input$Group[admitted]
  groups <- split(values, factor(ids, levels = unique(ids)))
} else {
  groups <- lapply(input, function(x) x[!is.na(x)])
}
sizes <- lengths(groups)
if (length(sizes) < 2L || any(sizes == 0L)) stop("Provide at least two groups with observations.")
x <- unlist(groups, use.names = FALSE)
if (any(!is.finite(x))) stop("Supply finite observations and leave absent values blank.")
g <- factor(rep(names(groups), sizes), levels = names(groups))
pairs <- combn(seq_along(groups), 2L, simplify = FALSE)
N <- length(x)
k <- length(groups)
rank_x <- rank(x, ties.method = "average")
means <- tapply(rank_x, g, mean)
tie_sum <- function(x) {
  counts <- as.double(rle(sort(x))$lengths)
  sum(counts^3 - counts)
}
C <- 1 - tie_sum(x) / (N^3 - N)
H <- 12 * sum(sizes * means^2) / (N * (N + 1)) - 3 * (N + 1)
Hc <- if (C > 0) H / C else NA_real_
pc <- pchisq(Hc, k - 1, lower.tail = FALSE)
if (C > 0) {
  omnibus <- kruskal.test(x, g)
  stopifnot(abs(omnibus$statistic - Hc) < 1e-11, abs(omnibus$p.value - pc) < 1e-11)
}
S2 <- var(rank_x)
df <- N - k
mse <- if (df > 0) sum((rank_x - means[g])^2) / df else NA_real_
if (df > 0 && C > 0) {
  stopifnot(isTRUE(all.equal(mse, S2 * (N - 1 - Hc) / df, tolerance = 1e-11)))
}
gate <- k >= 3L && is.finite(pc) && pc <= alpha && df > 0 && mse > 0
summary <- c(N = N, k = k, H = H, C = C, Hc = Hc,
             p = pchisq(H, k - 1, lower.tail = FALSE), pc = pc, pooled_variance = S2,
             residual_df = df, residual_mse = mse, conover_available = gate)
cat(R.version.string, "\n", file = stderr())
cat(paste(names(summary), format(summary, digits = 17, trim = TRUE), sep = "=", collapse = " "),
    "\n", file = stderr())

pair_results <- lapply(pairs, function(pair) {
  i <- pair[1L]
  j <- pair[2L]
  ni <- sizes[[i]]
  nj <- sizes[[j]]
  delta <- means[[i]] - means[[j]]
  B <- 1 / ni + 1 / nj
  se <- if (S2 > 0) sqrt(S2 * B) else NA_real_
  z <- delta / se
  conover_se <- if (gate) sqrt(mse * B) else NA_real_
  t <- delta / conover_se
  pair_diff <- z_pair <- q <- simultaneous <- NA_real_
  if (k >= 3L) {
    y <- c(groups[[i]], groups[[j]])
    pair_ranks <- rank(y, ties.method = "average")
    first <- seq_len(ni)
    pair_diff <- mean(pair_ranks[first]) - mean(pair_ranks[-first])
    L <- length(y)
    u <- sum(pair_ranks[first]) - ni * (ni + 1) / 2
    V <- ni * nj * ((L + 1) - tie_sum(y) / (L * (L - 1))) / 12
    if (V > 0) {
      z_pair <- (u - ni * nj / 2) / sqrt(V)
      q <- sqrt(2) * abs(z_pair)
      simultaneous <- ptukey(q, nmeans = k, df = Inf, lower.tail = FALSE)
    }
  }
  data.frame(group_a = names(groups)[i], group_b = names(groups)[j], n_a = ni, n_b = nj,
             pooled_difference = delta, dunn_se = se, dunn_z = z,
             dunn_raw = 2 * pnorm(abs(z), lower.tail = FALSE),
             conover_se = conover_se, conover_t = t, conover_df = if (gate) df else NA,
             conover_raw = if (gate) 2 * pt(abs(t), df, lower.tail = FALSE) else NA,
             dscf_difference = pair_diff, dscf_z = z_pair, dscf_q = q, dscf_p = simultaneous)
})
result <- do.call(rbind, pair_results)
for (method in c("dunn", "conover")) {
  for (adjustment in c("holm", "bonferroni")) {
    raw <- result[[paste0(method, "_raw")]]
    result[[paste(method, adjustment, sep = "_")]] <-
      if (all(is.finite(raw))) p.adjust(raw, method = adjustment) else rep(NA_real_, length(raw))
  }
}

if (requireNamespace("PMCMRplus", quietly = TRUE)) {
  cat("PMCMRplus ", as.character(packageVersion("PMCMRplus")), "\n", sep = "", file = stderr())
  by_pair <- function(model, column) {
    mat <- model[[column]]
    vapply(seq_len(nrow(result)), function(i) {
      mat[result$group_b[[i]], result$group_a[[i]]]
    }, numeric(1L))
  }
  compare <- function(title, model, expected_p, expected_stat, absolute = FALSE) {
    p <- by_pair(model, "p.value")
    statistic <- by_pair(model, "statistic")
    checked_statistic <- if (absolute) abs(statistic) else statistic
    if (absolute) expected_stat <- abs(expected_stat)
    evidence <- data.frame(method = title, group_a = result$group_a, group_b = result$group_b,
                           p_delta = p - expected_p, package_statistic = statistic,
                           reference_statistic = expected_stat,
                           statistic_delta = checked_statistic - expected_stat)
    write.table(evidence, file = stderr(), sep = ",", row.names = FALSE)
  }
  for (adjustment in c("holm", "bonferroni")) {
    compare(paste("Dunn", adjustment), PMCMRplus::kwAllPairsDunnTest(x, g, p.adjust.method = adjustment),
            result[[paste0("dunn_", adjustment)]], result$dunn_z, absolute = TRUE)
    if (gate) {
      compare(paste("Conover", adjustment),
              PMCMRplus::kwAllPairsConoverTest(x, g, p.adjust.method = adjustment),
              result[[paste0("conover_", adjustment)]], result$conover_t, absolute = TRUE)
    }
  }
  if (k >= 3L && all(is.finite(result$dscf_p))) {
    compare("DSCF", PMCMRplus::dscfAllPairsTest(x, g), result$dscf_p, result$dscf_q, absolute = TRUE)
  }
} else {
  cat("Optional PMCMRplus comparator is not installed.\n", file = stderr())
}

for (probability in c("dunn_holm", "dunn_bonferroni", "conover_holm", "conover_bonferroni", "dscf_p")) {
  p <- result[[probability]]
  result[[paste0(probability, "_decision")]] <-
    ifelse(is.na(p), "Unavailable", ifelse(p <= alpha, "Significant", "Not significant"))
}
write.csv(result, row.names = FALSE, na = "")
