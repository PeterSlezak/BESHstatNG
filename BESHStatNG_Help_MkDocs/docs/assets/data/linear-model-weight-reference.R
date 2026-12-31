# Independent base R reproduction of the worksheet control.
x <- 1:10
y <- c(5, 8, 7, 10, 14, 10, 18, 14, 24, 16)
initial <- lm(y ~ x)
e <- residuals(initial)
f <- fitted(initial)

raw <- list(
  ordinary = rep(1, length(y)),
  supplied = x,
  absolute = 1 / fitted(lm(abs(e) ~ x - 1))^2,
  squared = 1 / fitted(lm(I(e^2) ~ x - 1)),
  log_variance = exp(-fitted(lm(log(e^2) ~ x))),
  squared_fitted = 1 / f^2
)

check <- function(u, scale = "mean_one", alpha = 0.05) {
  stopifnot(all(is.finite(u)), all(u > 0))
  w <- if (scale == "mean_one") u / mean(u) else u
  fit <- lm(y ~ x, weights = w)
  design <- sqrt(w) * model.matrix(fit)
  factor <- qr(design)
  q <- qr.Q(factor)
  # qr.solve restores original coefficient order in the inverse map.
  inverse_map <- qr.coef(factor, diag(length(y)))
  weighted_residual <- sqrt(w) * residuals(fit)
  leverage <- rowSums(q^2)
  n <- length(y)
  df <- df.residual(fit)
  d <- list(HC0 = weighted_residual^2,
            HC1 = n / df * weighted_residual^2,
            HC2 = weighted_residual^2 / (1 - leverage),
            HC3 = (weighted_residual / (1 - leverage))^2)
  covariance <- c(list(model_based = vcov(fit)),
                  lapply(d, function(v) tcrossprod(sweep(inverse_map, 2, sqrt(v), "*"))))
  inference <- lapply(covariance, function(v) {
    se <- sqrt(diag(v))
    statistic <- coef(fit) / se
    critical <- qt(1 - alpha/2, df)
    list(covariance = v, se = se, t = statistic,
         p = 2 * pt(-abs(statistic), df),
         low = coef(fit) - critical * se, high = coef(fit) + critical * se)
  })
  list(w = w, beta = coef(fit), statistics = inference,
       df = df, sse = sum(weighted_residual^2), r2 = summary(fit)$r.squared)
}

options(digits = 16)
for (method in names(raw)) {
  fit <- check(raw[[method]])
  cat(method, "
")
  print(c(first_weight = fit$w[1], fit$beta, slope_model_se = unname(fit$statistics$model_based$se[2]),
          slope_hc3_se = unname(fit$statistics$HC3$se[2]), sse = fit$sse, df = fit$df, r2 = fit$r2))
}

# --keyed writes a full-precision tab-separated oracle indexed from zero.
# The built-in printout above remains the worksheet example.
if ("--keyed" %in% commandArgs(trailingOnly = TRUE)) {
  group <- (x - 1) %% 2
  z <- 1 + c(1, 0, 3, 5, 2, 1, 4, 6, 8, 9)
  designs <- list(
    small = list(X = cbind(1, x), Z = cbind(x), alpha = .05),
    distinct_z = list(X = cbind(1, x, group, x * group), Z = cbind(z * (1 - group), z * group), alpha = .1)
  )
  case_names <- c("Ordinary", "Supplied", "AbsoluteResidualSd", "SquaredResidualVariance", "LogVariance", "SquaredFittedResponse")
  index <- match("--keyed", commandArgs(trailingOnly = TRUE)) + 1
  path <- commandArgs(trailingOnly = TRUE)[index]
  out <- file(path, open = "wt")
  writeLines("case\tmethod\tscale\tcovariance\tmetric\trow\tcolumn\tvalue", out)
  options(digits = 17)
  for (case in names(designs)) {
    design <- designs[[case]]
    X <- design$X
    Z <- design$Z
    initial <- lm(y ~ X - 1)
    f <- fitted(initial)
    e <- residuals(initial)
    for (method in case_names) {
      aux <- switch(method,
        AbsoluteResidualSd = lm(abs(e) ~ Z - 1),
        SquaredResidualVariance = lm(I(e^2) ~ Z - 1),
        LogVariance = lm(log(e^2) ~ Z), NULL)
      raw <- switch(method, Ordinary = rep(1, length(y)), Supplied = x,
        AbsoluteResidualSd = 1 / fitted(aux)^2, SquaredResidualVariance = 1 / fitted(aux),
        LogVariance = exp(-fitted(aux)), SquaredFittedResponse = 1 / f^2)
      stopifnot(all(is.finite(raw)), all(raw > 0))
      for (scale in if (method == "Ordinary") "Original" else c("Original", "MeanOne")) {
        w <- if (scale == "Original") raw else raw / mean(raw)
        fit <- lm(y ~ X - 1, weights = w)
        xstar <- sqrt(w) * X
        residual <- residuals(fit)
        weighted <- sqrt(w) * residual
        factor <- qr(xstar)
        q <- qr.Q(factor)
        h <- rowSums(q*q)
        inverse_map <- qr.coef(factor, diag(length(y)))
        df <- df.residual(fit)
        d <- list(HC0 = weighted^2, HC1 = length(y)/df * weighted^2,
                  HC2 = weighted^2 / (1 - h), HC3 = (weighted / (1 - h))^2)
        matrices <- c(list(ModelBased = vcov(fit)),
                      lapply(d, function(v) tcrossprod(sweep(inverse_map, 2, sqrt(v), "*"))))
        sse <- sum(weighted^2)
        sst <- sum(w * (y - weighted.mean(y, w))^2)
        ssr <- sst - sse
        mse <- sse / df
        for (covariance in names(matrices)) {
          matrix <- matrices[[covariance]]
          se <- sqrt(diag(matrix))
          t <- coef(fit) / se
          critical <- qt(1 - design$alpha/2, df)
          fields <- list(applied = w, raw = raw, beta = coef(fit), residual = residual, fitted = fitted(fit),
            weighted_residual = weighted, leverage = h, covariance = matrix, se = se, t = t,
            p = 2 * pt(-abs(t), df), ci = cbind(coef(fit) - critical*se, coef(fit) + critical*se),
            df = df, sse = sse, ssr = ssr, sst = sst, mse = mse, rmse = sqrt(mse), r2 = ssr/sst,
            f = (ssr / (fit$rank - 1)) / mse)
          if (method %in% case_names[3:6]) fields <- c(fields, list(initial_fit = f, initial_residual = e))
          if (!is.null(aux)) fields <- c(fields, list(auxiliary = coef(aux), auxiliary_fitted = fitted(aux)))
          for (metric in names(fields)) {
            value <- as.matrix(fields[[metric]])
            coordinates <- which(matrix(TRUE, nrow(value), ncol(value)), arr.ind = TRUE)
            entries <- paste(case, method, scale, covariance, metric,
              if (metric %in% c("df", "sse", "ssr", "sst", "mse", "rmse", "r2", "f")) -1 else coordinates[,1]-1,
              if (is.matrix(fields[[metric]])) coordinates[,2]-1 else -1,
              sprintf("%.17g", value[coordinates]), sep = "\t")
            writeLines(entries, out)
          }
        }
      }
    }
  }
  close(out)
}
