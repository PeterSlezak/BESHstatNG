# R worked control for Fine-Gray. Run: Rscript --vanilla fine-gray-worked.R [--tsv]
data_text <- "ID\tTime\tStatus\tx\nA\t1\t2\t1\nB\t2\t0\t0\nC\t3\t1\t0\nD\t3\t1\t1\nE\t4\t1\t0\nF\t4\t1\t1\n"
if ("--tsv" %in% commandArgs(TRUE)) {
    cat(data_text)
} else {
    d <- read.delim(text = data_text)
    x <- as.matrix(d["x"])
    model <- cmprsk::crr(d$Time, d$Status, cov1 = x, failcode = 1, cencode = 0, variance = TRUE,
                         gtol = 1e-12, maxiter = 100L)
    cif <- predict(model, cov1 = matrix(c(0, 1), ncol = 1))
    cause_specific <- survival::coxph(survival::Surv(Time, Status == 1) ~ x, data = d, ties = "breslow")
    event <- factor(d$Status, levels = c(0, 1, 2), labels = c("Censor", "Target", "Other"))
    aj <- survival::survfit(survival::Surv(d$Time, event) ~ 1, timefix = FALSE)
    stopifnot(model$converged, length(model$uftime) == 2, all(model$uftime == c(3, 4)), abs(model$coef - log(5/sqrt(63))) < 1e-12)
    v <- c(model$coef, exp(model$coef), model$bfitj, sum(model$bfitj), tail(cif[,2], 1), tail(cif[,3], 1),
           unname(coef(cause_specific)), tail(aj$pstate[, match("Target", aj$states)], 1))
    k <- c("beta", "sHR", "jump3", "jump4", "baseline4", "CIF4_x0", "CIF4_x1", "cause_specific_beta", "AJ_target4")
    # x + 200 is represented by the same centered x used in this fit.
    shifted_baseline <- sum(model$bfitj) * exp(-200 * model$coef)
    stopifnot(is.finite(shifted_baseline), shifted_baseline > 0)
    v <- c(v, shifted_baseline, tail(cif[,2], 1), tail(cif[,3], 1))
    k <- c(k, "shift200_baseline4", "shift200_CIF4_x200", "shift200_CIF4_x201")
    cat("quantity,value\n")
    cat(paste0(k, ",", sprintf("%.17g", v)), sep = "\n")
}
