# Balanced Gaussian LMM control using base R. Add --tsv for the worksheet.
y <- rbind(c(6.5, 6, 8.5), c(5.5, 10, 11.5), c(10.5, 10, 12.5), c(9.5, 14, 15.5))
x <- cbind(1, c(-1, 0, 1))

if ("--tsv" %in% commandArgs(trailingOnly = TRUE)) {
  write.table(data.frame(Subject = rep(paste0("S", 1:4), each = 3),
                         X = rep(x[, 2], 4), Y = as.vector(t(y))),
              sep = "\t", row.names = FALSE, quote = FALSE)
  quit(save = "no")
}

emit <- function(label, ...) {
  fields <- list(...)
  values <- vapply(fields, function(v) paste(sprintf("%.12g", as.vector(t(v))), collapse = ","), "")
  cat(label, paste0(names(fields), "=", values), "\n")
}

groups <- nrow(y)
block_size <- ncol(y)
n <- length(y)
p <- ncol(x)
subject_coef <- t(qr.solve(x, t(y)))
within <- y - subject_coef %*% t(x)
centered <- sweep(subject_coef, 2, colMeans(subject_coef))

for (reml in c(TRUE, FALSE)) {
  method <- if (reml) "REML" else "ML"
  between_df <- groups - as.integer(reml)
  remaining_df <- groups * (block_size - 1) - as.integer(reml)
  slope_residual <- sum(within^2) / (n - groups * p)
  intercept_residual <- (sum(within^2) + sum(x[, 2]^2) * sum(centered[, 2]^2)) / remaining_df
  slope_g <- crossprod(centered) / between_df - slope_residual * solve(crossprod(x))
  intercept_g <- matrix(sum(centered[, 1]^2) / between_df - intercept_residual / block_size, 1)
  regimes <- list(intercept = list(z = x[, 1, drop = FALSE], g = intercept_g, r = intercept_residual),
                  slope = list(z = x, g = slope_g, r = slope_residual))
  summaries <- list()
  for (variant in names(regimes)) {
    item <- regimes[[variant]]
    z <- item$z
    g <- item$g
    v <- z %*% g %*% t(z) + item$r * diag(block_size)
    solved_x <- solve(v, x)
    information <- groups * crossprod(x, solved_x)
    beta <- solve(information, crossprod(solved_x, colSums(y)))
    marginal <- as.vector(x %*% beta)
    deviations <- sweep(y, 2, marginal)
    solved <- solve(v, t(deviations))
    blup <- t(g %*% t(z) %*% solved)
    conditional <- sweep(blup %*% t(z), 2, marginal, "+")
    objective <- (if (reml) n - p else n) * log(2 * pi) +
      groups * as.numeric(determinant(v)$modulus) + sum(deviations * t(solved))
    if (reml) objective <- objective + as.numeric(determinant(information)$modulus)
    q <- ncol(z)
    k <- q * (q + 1) / 2 + 1 + if (reml) 0 else p
    aic <- objective + 2 * k
    bic <- objective + log(n) * k
    summaries[[variant]] <- c(aic, bic)
    emit(paste(method, variant, sep = "-"), beta = as.vector(beta),
         se = sqrt(diag(solve(information))), g = g, r = item$r, v = v,
         blup = blup, conditional = conditional, conditional_residual = y - conditional,
         k = k, log_likelihood = -objective / 2, objective = objective, aic = aic, bic = bic)
  }
  emit(paste0(method, "-slope-minus-intercept"),
       delta_aic_bic = summaries$slope - summaries$intercept)
}
