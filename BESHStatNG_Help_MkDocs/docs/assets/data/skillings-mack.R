x <- rbind(c(1,3,NA,2), c(2,NA,4,NA), c(NA,1,3,NA), c(2,4,3,NA), c(NA,NA,5,4))
skillings <- function(x) {
  score <- numeric(ncol(x))
  covariance <- matrix(0, ncol(x), ncol(x))
  for (i in seq_len(nrow(x))) {
    selected <- which(!is.na(x[i, ]))
    m <- length(selected)
    if (m < 2) next
    score[selected] <- score[selected] + sqrt(12 / (m + 1)) * (rank(x[i, selected]) - (m + 1) / 2)
    covariance[selected, selected] <- covariance[selected, selected] + m * diag(m) - 1
  }
  keep <- seq_len(ncol(x) - 1)
  if (qr(covariance)$rank != length(keep)) return(NA_real_)
  drop(crossprod(score[keep], qr.solve(covariance[keep, keep], score[keep])))
}
stat <- skillings(x)
stopifnot(abs(stat - 37 / 7) < 1e-12)
print(c(statistic = stat, df = 3, p = pchisq(stat, 3, lower.tail = FALSE)))
isolated <- rbind(c(1,2,NA), c(2,1,NA))
stopifnot(is.na(skillings(isolated)))
bridged <- rbind(isolated, c(NA,4,5))
stopifnot(abs(skillings(bridged) - 1) < 1e-12)
print(c(bridged = skillings(bridged), df = 2, p = pchisq(skillings(bridged), 2, lower.tail = FALSE)))
