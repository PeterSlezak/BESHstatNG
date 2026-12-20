# Run with Rscript --vanilla mmrm-worked.R. Uses base R.
identity <- data.frame(
    subject = rep(1:3, each = 2),
    visit = rep(0:1, 3),
    y = c(1.1, 2.9, 0.8, 3.2, 1.1, 2.9)
)
fit <- lm(y ~ visit, data = identity)
rss <- sum(resid(fit)^2)
n <- nrow(identity)
variance <- rss / n
se <- sqrt(diag(variance * solve(crossprod(model.matrix(fit)))))
cat(sprintf("A intercept=%.12g visit=%.12g rss=%.12g variance_ml=%.12g variance_reml=%.12g loglik_ml=%.12g se_intercept=%.12g se_visit=%.12g\n",
            coef(fit)[[1]], coef(fit)[[2]], rss, variance, rss / df.residual(fit),
            as.numeric(logLik(fit)), se[[1]], se[[2]]))

unstructured <- matrix(c(1, 2, 2, 5, 4, 5, 5, 8), ncol = 2, byrow = TRUE)
means <- colMeans(unstructured)
ss <- crossprod(sweep(unstructured, 2, means))
m <- nrow(unstructured)
sigma_reml <- ss / (m - 1L)
sigma_ml <- ss / m
contrast <- c(-1, 1)
cat(sprintf("B mean_visit_0=%.12g mean_visit_1=%.12g change=%.12g variance_change_reml=%.12g\n",
            means[[1]], means[[2]], diff(means), drop(crossprod(contrast, sigma_reml %*% contrast)) / m))
for (i in seq_len(nrow(ss))) {
    for (j in seq_len(ncol(ss))) {
        cat(sprintf("B_cov_%d_%d reml=%.12g ml=%.12g\n", i, j, sigma_reml[i, j], sigma_ml[i, j]))
    }
}
