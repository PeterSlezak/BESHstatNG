# Independent weighted Gaussian AR(1) GEE example. Base R suffices.
observations <- do.call(rbind, lapply(0:11, function(g) {
    v <- if (g %% 7 == 0) c(0, 2) else 0:2
    x <- .19 * g + .4 * v + .1 * ((g + 2 * v) %% 4)
    offset <- .03 * (g - 6) + .02 * v
    residual <- .44 * sin(1.7 * g + 2.3 * v) + .4 * cos(.63 * g)
    data.frame(y=1.25 + .65 * x + offset + residual, x=x, subject=g,
               visit=c(2, 5, 11)[v + 1], weight=.7 + .13 * ((2 * g + v) %% 7), offset=offset)
}))
clusters <- split(observations, observations$subject)

evaluate <- function(rho) {
    blocks <- lapply(clusters, function(g) {
        X <- cbind(1, g$x)
        R <- rho ^ abs(outer(seq_len(nrow(g)), seq_len(nrow(g)), "-"))
        K <- sweep(t(solve(R, X)), 2, g$weight, "*")
        list(X=X, z=g$y - g$offset, K=K, w=g$weight)
    })
    B <- Reduce(`+`, lapply(blocks, function(b) b$K %*% b$X))
    beta <- drop(solve(B, Reduce(`+`, lapply(blocks, function(b) b$K %*% b$z))))
    residuals <- lapply(blocks, function(b) drop(b$z - b$X %*% beta))
    n <- nrow(observations)
    m <- n - length(clusters)
    pearson <- sum(mapply(function(b, e) sum(b$w * e^2), blocks, residuals))
    scale <- pearson / (sum(observations$weight) * (n - 2) / n)
    roots <- lapply(blocks, function(b) sqrt(head(b$w, -1) * tail(b$w, -1)))
    numerator <- sum(mapply(function(r, e) sum(r * head(e, -1) * tail(e, -1)), roots, residuals))
    moment <- numerator / (sum(unlist(roots)) * (m - 2) / m * scale)
    scores <- mapply(function(b, e) solve(B, b$K %*% e), blocks, residuals, SIMPLIFY=FALSE)
    covariance <- 1.25 * Reduce(`+`, lapply(scores, tcrossprod))
    list(error=rho - moment, beta=beta, standard_error=sqrt(diag(covariance)), pearson_scale=scale)
}

rho <- uniroot(function(value) evaluate(value)$error, c(-.8, .8), tol=1e-12)$root
fit <- evaluate(rho)
cat(sprintf("observations=%d clusters=%d beta=%.14g,%.14g se=%.14g,%.14g rho=%.14g pearson_scale=%.14g\n",
            nrow(observations), length(clusters), fit$beta[1], fit$beta[2], fit$standard_error[1],
            fit$standard_error[2], rho, fit$pearson_scale))
