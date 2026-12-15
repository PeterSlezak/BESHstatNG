# Reproduce the two blocked analyses at alpha .05, using base R.
options(digits = 15)
args <- commandArgs(trailingOnly = FALSE)
script <- sub("^--file=", "", args[startsWith(args, "--file=")])
data <- read.csv(file.path(dirname(script), "worked-blocks.csv"), check.names = FALSE)
alpha <- .05
visits <- c("Baseline", "Week 4", "Week 8")

repeated_anova <- function(values, subjects, include_pairs) {
    n <- nrow(values)
    k <- ncol(values)
    q <- k - 1
    wide <- data.frame(subject = factor(subjects, levels = subjects),
                       values, check.names = FALSE)
    long <- stack(wide[visits[seq_len(k)]])
    long$subject <- rep(wide$subject, k)
    error_df <- (n - 1) * q
    grand_mean <- mean(values)
    cond_ss <- n * sum((colMeans(values) - grand_mean)^2)
    subject_ss <- k * sum((rowMeans(values) - grand_mean)^2)
    total_ss <- sum((values - grand_mean)^2)
    anchored <- sweep(values, 1, values[,1], "-")
    centered <- sweep(anchored, 2, colMeans(anchored), "-")
    residual_ss <- sum(sweep(centered, 1, rowMeans(centered), "-")^2)
    print(c(condition_SS = cond_ss, subject_SS = subject_ss,
            error_SS = residual_ss, total_SS = total_ss))
    print(c(condition_df = q, subject_df = n - 1,
            error_df = error_df, total_df = n * k - 1))
    if (n < 2) {
        cat("RM: fewer than two complete subjects, inference unavailable\n")
        return(invisible(NULL))
    }
    if (residual_ss == 0) {
        cat("RM: no estimable residual variance\n")
        return(invisible(NULL))
    }
    fit <- aov(values ~ ind + Error(subject/ind), data = long)
    print(summary(fit))
    ms_error <- residual_ss / error_df
    f_statistic <- cond_ss / q / ms_error
    print(c(F = f_statistic, F_df1 = q, F_df2 = error_df,
            p_F = pf(f_statistic, q, error_df, lower.tail = FALSE)))
    contrasts <- contr.helmert(k)
    H <- sweep(contrasts, 2, sqrt(colSums(contrasts^2)), "/")
    C <- cov(values %*% H)
    gg <- sum(diag(C))^2 / (q * sum(C^2))
    hf_denominator <- q * (n - 1 - q*gg)
    hf_raw <- if (hf_denominator == 0) NA_real_ else (n*q*gg - 2) / hf_denominator
    if (k == 2) {
        gg <- hf <- 1
        cat("Mauchly: inapplicable because sphericity is automatic with two treatments\n")
    } else {
        hf <- if (is.finite(hf_raw) && hf_raw > 0) min(1, hf_raw) else NA_real_
    }
    print(c(GG = gg, GG_df1 = q*gg, GG_df2 = error_df*gg,
            GG_p = pf(f_statistic, q*gg, error_df*gg, lower.tail = FALSE)))
    print(c(HF_raw = hf_raw, HF_applied = hf, HF_df1 = q*hf, HF_df2 = error_df*hf,
            HF_p = pf(f_statistic, q*hf, error_df*hf, lower.tail = FALSE)))
    if (k == 3 && n > q && qr(C)$rank == q) print(mauchly.test(lm(values ~ 1), X = ~1))
    if (include_pairs) {
        for (pair in combn(k, 2, simplify = FALSE)) {
            diffs <- values[,pair[1]] - values[,pair[2]]
            mean_diff <- mean(diffs)
            for (method in c("paired variance", "pooled variance")) {
                se <- if (method == "paired variance") sd(diffs)/sqrt(2*n) else sqrt(ms_error/n)
                df <- if (method == "paired variance") n - 1 else error_df
                cat(visits[pair], method, "\n")
                if (!is.finite(se) || se <= 0) {
                    print(c(mean_diff = mean_diff, df = df))
                    cat("Inference unavailable\n")
                    next
                }
                range_q <- abs(mean_diff) / se
                p <- ptukey(range_q, k, df, lower.tail = FALSE)
                half_width <- qtukey(1 - alpha, k, df) * se
                print(c(mean_diff = mean_diff, df = df, q = range_q, p = p,
                        lower = mean_diff - half_width, upper = mean_diff + half_width))
            }
        }
    }
}

friedman <- function(values, include_pairs) {
    b <- nrow(values)
    k <- ncol(values)
    ranks <- t(apply(values, 1, rank, ties.method = "average"))
    sums <- colSums(ranks)
    means <- sums / b
    cat("Friedman sum and mean ranks\n")
    print(rbind(sums, means))
    if (b < 2) {
        cat("Friedman: fewer than two complete blocks, inference unavailable\n")
        return(invisible(NULL))
    }
    tie <- sum(apply(values, 1, function(row) sum(table(row)^3 - table(row))))
    correction <- 1 - tie / (b * (k^3 - k))
    if (correction == 0) {
        cat("Friedman: all blocks tied, no omnibus inference\n")
        return(invisible(NULL))
    }
    df1 <- k - 1
    df2 <- (b - 1) * df1
    test <- friedman.test(values)
    Q <- unname(test$statistic)
    print(c(tie_correction = correction, Q = Q, df1 = df1, p_chisq = test$p.value))
    if (all(sweep(ranks, 2, ranks[1,], "-") == 0)) {
        cat("Friedman F: concordant ranks, mathematical limit F=Inf, p=0\n")
    } else {
        F <- (b - 1) * Q / (b * df1 - Q)
        print(c(F = F, df1 = df1, df2 = df2, p_F = pf(F, df1, df2, lower.tail = FALSE)))
    }
    if (include_pairs) {
        conover_scale <- sqrt(2*b*sum(sweep(ranks, 2, means, "-")^2)/df2)
        dunn_scale <- sqrt(b*k*(k+1)/6)
        nemenyi_scale <- sqrt(k*(k+1)/(12*b))
        print(c(Nemenyi_CD = qtukey(1 - alpha, k, Inf) * nemenyi_scale))
        for (pair in combn(k, 2, simplify = FALSE)) {
            d <- unname(sums[pair[1]] - sums[pair[2]])
            cat(visits[pair], "\n")
            print(c(rank_sum_diff = d,
                    conover_p = if (conover_scale > 0) 2*pt(abs(d)/conover_scale, df2, lower.tail = FALSE) else NA_real_,
                    dunn_p = min(1, choose(k, 2)*2*pnorm(abs(d)/dunn_scale, lower.tail = FALSE)),
                    nemenyi_p = ptukey(abs(d/b)/nemenyi_scale, k, Inf, lower.tail = FALSE)))
        }
    }
}

for (scenario in unique(data$scenario)) {
    rows <- data[data$scenario == scenario, ]
    columns <- if (scenario == "two-treatments") visits[1:2] else visits
    complete <- complete.cases(rows[columns])
    values <- as.matrix(rows[complete, columns])
    cat("\n", scenario, " admitted:", rows$subject[complete],
        " excluded:", rows$subject[!complete], "\n", sep = " ")
    if (scenario %in% c("visits", "spherical", "additive", "rm-tail", "two-treatments", "mixed-tukey", "one-after-deletion")) {
        repeated_anova(values, rows$subject[complete], scenario %in% c("visits", "mixed-tukey"))
    }
    if (scenario %in% c("visits", "friedman-f", "concordant", "all-tied", "friedman-tail", "friedman-tail-swap", "one-after-deletion")) {
        friedman(values, scenario %in% c("visits", "friedman-tail", "friedman-tail-swap"))
    }
}
