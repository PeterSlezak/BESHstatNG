# Run from the directory containing both example CSVs.
options(contrasts = c("contr.sum", "contr.poly"), digits = 16)
has_car <- requireNamespace("car", quietly = TRUE)
has_emmeans <- requireNamespace("emmeans", quietly = TRUE)

design <- function(fit, grid) {
  model.matrix(delete.response(terms(fit)), grid, contrasts.arg = fit$contrasts)
}

linear_summary <- function(fit, L, adjustment = "none") {
  estimate <- drop(L %*% coef(fit))
  se <- sqrt(diag(L %*% vcov(fit) %*% t(L)))
  df <- df.residual(fit)
  raw <- 2 * pt(-abs(estimate / se), df)
  level <- if (adjustment == "bonferroni") .05 / nrow(L) else .05
  critical <- qt(level / 2, df, lower.tail = FALSE)
  data.frame(estimate, se, df, lower = estimate - critical * se,
             upper = estimate + critical * se, raw, adjusted = p.adjust(raw, adjustment))
}

joint <- function(fit, L) {
  estimate <- L %*% coef(fit)
  df <- df.residual(fit)
  q <- nrow(L)
  F <- drop(crossprod(estimate, solve(L %*% vcov(fit) %*% t(L), estimate))) / q
  c(df = q, F = F, p = pf(F, q, df, lower.tail = FALSE))
}

nested <- function(reduced, larger, error = larger) {
  q <- df.residual(reduced) - df.residual(larger)
  ss <- deviance(reduced) - deviance(larger)
  df <- df.residual(error)
  F <- (ss / q) / (deviance(error) / df)
  c(df = q, SS = ss, F = F, p = pf(F, q, df, lower.tail = FALSE))
}

d <- read.csv("treatment-site.csv")
d$Treatment <- factor(d$Treatment, levels = c("A", "B", "C"))
d$Site <- factor(d$Site, levels = c("L", "H"))
d$Z <- d$X - mean(d$X)
one <- lm(Y ~ Z + Treatment, data = d)
one_slopes <- lm(Y ~ Z * Treatment, data = d)
two <- lm(Y ~ Z + Treatment * Site, data = d)
two_slopes <- lm(Y ~ Treatment * Site * Z, data = d)
additive <- lm(Y ~ Z + Treatment + Site, data = d)
cell_grid <- expand.grid(Treatment = levels(d$Treatment), Site = levels(d$Site), Z = 0)
for (fit in list(one, two)) {
  print(summary(fit))
  matrix <- model.matrix(fit)
  identity <- diag(ncol(matrix))
  print(sapply(seq_along(attr(terms(fit), "term.labels")), function(i) {
    joint(fit, identity[attr(matrix, "assign") == i, , drop = FALSE])
  }), digits = 16)
  if (has_car) {
    print(car::Anova(fit, type = 2))
    print(car::Anova(fit, type = 3))
  }
  cells <- design(fit, cell_grid)
  margins <- rowsum(cells, cell_grid$Treatment) / length(levels(d$Site))
  pairs <- rbind("B - A" = margins["B", ] - margins["A", ],
                 "C - A" = margins["C", ] - margins["A", ],
                 "C - B" = margins["C", ] - margins["B", ])
  print(linear_summary(fit, margins))
  print(linear_summary(fit, pairs, "holm"))
  print(linear_summary(fit, pairs, "bonferroni"))
  if (has_emmeans) {
    means <- emmeans::emmeans(fit, ~ Treatment, weights = "equal", at = list(Z = 0))
    print(confint(means, adjust = "none", level = 0.95))
    print(emmeans::test(emmeans::contrast(means, "revpairwise"), adjust = "holm"))
  }
}
print(anova(lm(Y ~ 1, data = d), lm(Y ~ Z, data = d), one, additive, two))
cat("Treatment Type II (crossed)\n")
print(nested(lm(Y ~ Z + Site, data = d), additive, two))
print(anova(one, one_slopes))
print(anova(two, two_slopes))
cell <- design(two, cell_grid)
print(cbind(cell_grid, linear_summary(two, cell)))
for (site in levels(d$Site)) {
  slice <- cell[cell_grid$Site == site, , drop = FALSE]
  print(joint(two, sweep(slice[-1, , drop = FALSE], 2, slice[1, ], "-")))
}
if (has_emmeans) print(emmeans::joint_tests(two, by = "Site", at = list(Z = 0)))

g <- read.csv("varying-slopes.csv")
g$Group <- factor(g$Group, levels = c("G1", "G2"))
g$Z <- g$X - mean(g$X)
varying <- lm(Y ~ Group * Z, data = g)
print(summary(varying))
print(anova(lm(Y ~ Group + Z, data = g), varying))
groups <- data.frame(Group = levels(g$Group), Z = 0)
intercepts <- design(varying, groups)
slopes <- design(varying, transform(groups, Z = 1)) - intercepts
print(linear_summary(varying, intercepts))
print(linear_summary(varying, slopes))
if (has_emmeans) print(emmeans::emtrends(varying, ~ Group, var = "Z"))
L <- rbind(c(0, -2, 0, 0), c(0, 0, 0, -2))
stopifnot(identical(names(coef(varying)), c("(Intercept)", "Group1", "Z", "Group1:Z")))
delta <- drop(L %*% coef(varying))
S <- L %*% vcov(varying) %*% t(L)
t2 <- qt(0.975, df.residual(varying))^2
roots <- polyroot(c(delta[1]^2 - t2*S[1, 1],
                    2*(delta[1]*delta[2] - t2*S[1, 2]),
                    delta[2]^2 - t2*S[2, 2]))
print(sort(Re(roots)) + mean(g$X))
print(sort(Re(roots)) + mean(g$X + 100))
sessionInfo()
