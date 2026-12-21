# Direct multistate Aalen–Johansen point estimates for the ten-subject example.
library(survival)

data <- data.frame(
  ID = sprintf("S%02d", 1:10),
  Time = c(0, 1, 1, 1, 2, 3, 3, 3, 4, 4),
  Status = c(0, 1, 2, 0, 0, 1, 1, 2, 2, 0)
)
if ("--tsv" %in% commandArgs(trailingOnly = TRUE)) {
  write.table(data, sep = "\t", row.names = FALSE, quote = FALSE)
} else {
  data$Event <- factor(data$Status, levels = c(0, 1, 2))
  fit <- survfit(Surv(Time, Event, type = "mstate") ~ 1, data = data,
                 timefix = FALSE, se.fit = FALSE, conf.type = "none", na.action = na.fail)
  stopifnot(identical(fit$states, c("(s0)", "1", "2")))
  censored <- if (is.matrix(fit$n.censor)) rowSums(fit$n.censor) else fit$n.censor
  report <- data.frame(Time = fit$time, Y = fit$n.risk[, 1],
                       d1 = fit$n.event[, 2], d2 = fit$n.event[, 3],
                       Censored = censored, Survival = fit$pstate[, 1],
                       CIF1 = fit$pstate[, 2], CIF2 = fit$pstate[, 3])
  stopifnot(max(abs(fit$pstate[nrow(fit$pstate), ] - c(7, 19, 19) / 45)) < 1e-12)
  write.table(report, sep = ",", row.names = FALSE, quote = FALSE)
}
