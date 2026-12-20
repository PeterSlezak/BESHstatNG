# Run with Rscript --vanilla cox-worked.R. Requires the survival package.
library(survival)

control_a <- data.frame(
    time = 1:6,
    status = c(1, 0, 1, 0, 1, 0),
    x = c(1, 0, 1, 0, 0, 1),
    stratum = rep(c("A", "B", "C"), each = 2)
)
control_b <- data.frame(
    time = c(1, 1, 2, 2),
    status = c(1, 1, 0, 0),
    x = c(0, 1, 0, 1)
)
run <- function(label, formula, data, ties) {
    fit <- coxph(formula, data = data, ties = ties, robust = FALSE,
                 control = coxph.control(timefix = FALSE))
    cat(sprintf("%s %s beta=%.12g HR=%.12g variance=%.12g null=%.12g fitted=%.12g\n",
                label, ties, coef(fit)[[1]], exp(coef(fit)[[1]]),
                vcov(fit)[1, 1], fit$loglik[[1]], fit$loglik[[2]]))
}
for (ties in c("breslow", "efron", "exact")) {
    run("A stratified", Surv(time, status) ~ x + strata(stratum), control_a, ties)
    run("A pooled", Surv(time, status) ~ x, control_a, ties)
    run("B", Surv(time, status) ~ x, control_b, ties)
}
