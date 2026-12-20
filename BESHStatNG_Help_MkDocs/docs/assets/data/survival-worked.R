# Right-censored observations: 1 = event, 0 = censored; all times are exact integers.
# survfit uses log-log pointwise confidence limits. survdiff rho = 0 is ordinary
# log-rank; tied censors remain at risk for the events at their observed time.
library(survival)

data <- data.frame(
  time = c(1, 2, 2, 4, 1, 2, 3, 4),
  status = c(1, 1, 0, 0, 0, 1, 1, 1),
  group = rep(c("A", "B"), each = 4),
  stratum = c("S1", "S2", "S1", "S2", "S2", "S1", "S2", "S1")
)

curves <- survfit(Surv(time, status) ~ group, data = data, conf.type = "log-log")
pooled <- survdiff(Surv(time, status) ~ group, data = data, rho = 0)
stratified <- survdiff(Surv(time, status) ~ group + strata(stratum), data = data, rho = 0)

stopifnot(isTRUE(all.equal(unname(curves$surv), c(3/4, 1/2, 1/2, 1, 2/3, 1/3, 0))),
          isTRUE(all.equal(pooled$chisq, 10/101)),
          isTRUE(all.equal(unname(pooled$var[1, 1]), 101/90)),
          isTRUE(all.equal(stratified$chisq, 0)),
          isTRUE(all.equal(unname(stratified$var[1, 1]), 17/18)))

print(summary(curves, censored = TRUE))
cat(sprintf("Pooled chi-square %.15g, df 1, p %.15g\n", pooled$chisq,
            pchisq(pooled$chisq, 1, lower.tail = FALSE)))
cat(sprintf("Stratified chi-square %.15g, df 1, p %.15g\n", stratified$chisq,
            pchisq(stratified$chisq, 1, lower.tail = FALSE)))
