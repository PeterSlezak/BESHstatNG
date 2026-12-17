# Independent base R references for the Office linear model examples.
# Run with Rscript --vanilla linear-model-reference.R.
options(digits = 17)
cat(R.version.string, "\n")
rows <- read.table(text = "
Y A B X
9 1 1 -2
12 1 1 1
10 1 1 3
12 1 2 -1
16 1 2 2
13 2 1 0
12 2 1 2
15 2 2 -2
18 2 2 1
20 2 2 4
19 3 1 -1
18 3 1 2
20 3 2 -1
23 3 2 1
28 3 2 3
25 3 2 4", header = TRUE)
hand <- data.frame(Y = c(1, 3, 4, 8, 9), X = 0:4)
for (fit in list(lm(Y ~ X, hand), lm(Y ~ 0 + X, hand), lm(Y ~ X, hand, weights = c(1, 2, 1, 3, 1)))) {
  print(summary(fit))
  print(anova(fit))
  print(confint(fit))
  print(cbind(fitted(fit), residuals(fit), hatvalues(fit), rstandard(fit), cooks.distance(fit)))
}

audit <- function(reference, order, alpha) {
  D <- transform(rows, A = relevel(factor(A), as.character(reference)), B = factor(B))
  fit <- lm(Y ~ A * B + X, data = D)
  design <- model.matrix(fit)
  assigned <- attr(design, "assign")
  native_order <- attr(terms(fit), "term.labels")
  blocks <- setNames(lapply(seq_along(native_order), function(i) which(assigned == i)), native_order)
  bases <- list(A = "A", B = "B", X = "X", "A:B" = c("A", "B"))
  nested <- function(keys) {
    sub <- lm.fit(design[, c(1, unlist(blocks[keys], use.names = FALSE)), drop = FALSE], D$Y)
    c(sum(sub$residuals^2), sub$rank)
  }
  print(design[, c(1, unlist(blocks[order], use.names = FALSE)), drop = FALSE])
  print(coef(summary(fit)))
  print(confint(fit, level = 1 - alpha))
  print(vcov(fit))
  print(anova(fit))
  for (type in 1:3) {
    print(do.call(rbind, lapply(seq_along(order), function(i) {
      key <- order[i]
      large <- switch(type, order[seq_len(i)], order[!vapply(bases[order], function(other)
        length(other) > length(bases[[key]]) && all(bases[[key]] %in% other), logical(1))], order)
      small <- nested(setdiff(large, key))
      large <- nested(large)
      ss <- small[1] - large[1]
      df <- large[2] - small[2]
      f <- ss / df / sigma(fit)^2
      setNames(c(type, df, ss, f, pf(f, df, df.residual(fit), lower.tail = FALSE)), c("Type", "df", "SS", "F", "p"))
    })))
  }
  if (requireNamespace("car", quietly = TRUE)) {
    print(packageVersion("car"))
    print(car::Anova(fit, type = 2))
    print(car::Anova(fit, type = 3))
  } else cat("car unavailable; explicit nested fits above\n")
  print(cbind(fitted(fit), resid(fit), hatvalues(fit), rstandard(fit), cooks.distance(fit), resid(fit)/(1-hatvalues(fit))))
}
audit(1, c("A", "B", "A:B", "X"), 0.05)
audit(3, c("A", "B", "A:B", "X"), 0.10)
audit(1, c("B", "X", "A", "A:B"), 0.05)

# Small-tail witness for the difference between lower-CDF subtraction and a direct tail.
x <- 0:19
y <- 1 + 2*x + ifelse(x %% 2 == 0, 0.01, -0.01)
small <- summary(lm(y ~ x))$fstatistic
print(small)
tail <- pf(small[1], small[2], small[3], lower.tail = FALSE)
stopifnot(abs(tail / 1.33258798660923825e-56 - 1) < 1e-10)
print(c(cdf_subtraction = 1-pf(small[1], small[2], small[3]), upper_tail = tail))
