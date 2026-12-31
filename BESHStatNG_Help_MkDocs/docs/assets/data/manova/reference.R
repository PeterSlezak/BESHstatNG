# R 4.5.1. Run from this directory. Uses base R and explicit, ordered factors.
options(digits = 17, contrasts = c("contr.sum", "contr.poly"))
cat(R.version.string, "\n")
for (name in c("Pillai", "Wilks", "HL", "Roy")) print(get(name, envir = asNamespace("stats")))
cat("Optional packages:", sapply(c("car", "emmeans"), requireNamespace, quietly = TRUE), "\n")
for (name in c("one", "two", "unbalanced", "repeated")) {
  d <- read.csv(paste0(name, ".csv"))
  d$A <- factor(d$A, levels = c("A1", "A2", "A3"))
  if ("B" %in% names(d)) d$B <- factor(d$B, levels = c("B1", "B2"))
  if (name == "repeated") {
    d$Y1 <- d$T2 - d$T1
    d$Y2 <- d$T3 - d$T2
  }
  full <- if ("B" %in% names(d)) cbind(Y1, Y2) ~ A * B else cbind(Y1, Y2) ~ A
  fit <- manova(full, d)
  cat("\n", name, "Type I\n")
  for (criterion in c("Pillai", "Wilks", "Hotelling-Lawley", "Roy")) print(summary(fit, test = criterion)$stats)
  print(crossprod(residuals(fit)))
  if ("B" %in% names(d) && requireNamespace("car", quietly = TRUE)) {
    for (type in c(2, 3)) print(summary(car::Anova(lm(full, d), type = type), multivariate = TRUE))
  }
  if (name == "repeated" && requireNamespace("car", quietly = TRUE)) {
    print(summary(car::Anova(lm(cbind(T1,T2,T3) ~ A, d), type = 3,
      idata = data.frame(occasion = factor(1:3)), idesign = ~ occasion), multivariate = TRUE))
  }
  if (name == "one") {
    v <- df.residual(fit)
    S <- crossprod(residuals(fit)) / v
    groups <- split(d[, c("Y1", "Y2")], d$A)
    tt <- combn(groups, 2, FUN = function(pair) {
      delta <- colMeans(pair[[1]]) - colMeans(pair[[2]])
      drop(t(delta) %*% solve(S, delta)) / sum(1 / lengths(lapply(pair, row.names)))
    })
    raw <- pf((v-1)*tt/(v*2), 2, v-1, lower.tail = FALSE)
    print(cbind(tt, raw, holm = p.adjust(raw, "holm")))
  }
}

# Read signed planned contrasts by cell key, independently using base R.
for (name in c("two", "unbalanced")) {
  d <- read.csv(paste0(name, ".csv"))
  cells <- paste(d$A, d$B, sep = " / ")
  grouped <- split(d[, c("Y1", "Y2")], cells)
  means <- t(vapply(grouped, colMeans, numeric(2)))
  n <- vapply(grouped, nrow, integer(1))
  v <- nrow(d) - length(n)
  S <- Reduce("+", lapply(grouped, function(x) crossprod(sweep(as.matrix(x), 2, colMeans(x))))) / v
  grid <- read.csv("contrasts.csv", check.names = FALSE)
  stopifnot(identical(names(grid)[1], "Contrast"), !anyDuplicated(names(grid)),
            setequal(names(grid)[-1], names(grouped)), !anyDuplicated(grid$Contrast),
            all(nzchar(grid$Contrast)))
  weights <- as.matrix(grid[, names(grouped)])
  stopifnot(all(is.finite(weights)), all(rowSums(abs(weights)) > 0),
            all(abs(rowSums(weights)) <= 1e-14 * rowSums(abs(weights))))
  delta <- weights %*% means
  c <- rowSums(sweep(weights^2, 2, n, "/"))
  T2 <- rowSums((delta %*% solve(S)) * delta) / c
  raw <- pf((v-1)*T2/(2*v), 2, v-1, lower.tail = FALSE)
  print(data.frame(fixture = name, label = grid$Contrast, delta, T2, raw, holm = p.adjust(raw, "holm")))
}

d <- read.csv("repeated.csv")
g <- factor(d$A, levels = c("A1", "A2", "A3"))
x <- model.matrix(~ g)
v <- nrow(d) - ncol(x)
y <- as.matrix(d[, c("T1", "T2", "T3")])
test.occasion <- function(y) {
  z <- cbind(y[, 2]-y[, 1], y[, 3]-y[, 2])
  fit <- lm.fit(x, z)
  L <- c(1, 0, 0) # equal-weight fitted grand mean with sum contrasts
  delta <- drop(L %*% fit$coefficients)
  c <- drop(L %*% solve(crossprod(x), L))
  F <- (v-1) * drop(crossprod(delta, solve(crossprod(fit$residuals), delta))) / (2*c)
  c(F = F, p = pf(F, 2, v-1, lower.tail = FALSE))
}
stopifnot(identical(test.occasion(y), test.occasion(y + 57e12)),
          identical(test.occasion(y), test.occasion(y - 57e12)))
print(test.occasion(y))
pairs <- do.call(rbind, lapply(c("grand", levels(g)), function(group) {
  weights <- if (group == "grand") rep(1/3, 3) else as.numeric(levels(g) == group)
  t(combn(1:3, 2, function(pair) {
    delta <- y[, pair[1]] - y[, pair[2]]
    means <- tapply(delta, g, mean)
    E <- sum((delta - means[g])^2)
    estimate <- sum(weights * means)
    se <- sqrt(sum(weights^2 / table(g)) * E / v)
    F <- (estimate / se)^2
    half <- qt(1 - .05/(2*12), v) * se
    unname(c(first = pair[1], second = pair[2], estimate = estimate, se = se, F = F,
      df1 = 1, df2 = v, p = pf(F, 1, v, lower.tail = FALSE), lower = estimate-half, upper = estimate+half))
  }))
}))
colnames(pairs) <- c("first", "second", "estimate", "se", "F", "df1", "df2", "p", "lower", "upper")
holm <- p.adjust(pairs[, "p"], "holm")
print(data.frame(group = rep(c("grand", levels(g)), each = 3), pairs, holm, reject = holm < .05))
