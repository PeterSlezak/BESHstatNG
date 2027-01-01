# Run with Rscript --vanilla stepwise-reference.R
options(digits = 14)
d <- expand.grid(A = c(-1, 1), B = c(-1, 1), C = c(-1, 1), D = c(-1, 1))
d$Y <- with(d, 100 + 15*A + 5*B + 2*C + 5*A*B)
success <- with(d, 10 + 4*A + B + 2*A*B)
b <- d[rep(seq_len(nrow(d)), each = 20), c("A", "B", "C", "D")]
b$Y <- as.integer(rep(1:20, nrow(d)) <= rep(success, each = 20))
write.csv(d, "stepwise-linear.csv", row.names = FALSE)
write.csv(b, "stepwise-binomial.csv", row.names = FALSE)

scope <- list(lower = ~1, upper = ~A+B+C+D)
for (family_name in c("linear", "binary")) {
  for (direction in c("forward", "backward", "both")) {
    start <- if (direction == "forward") Y ~ 1 else Y ~ A+B+C+D
    initial <- if (family_name == "linear") lm(start, data = d, na.action = na.fail) else
      glm(start, data = b, family = binomial(), na.action = na.fail)
    for (penalty in c(2, log(nobs(initial)))) {
      cat("\n", family_name, direction, "k", penalty, "\n")
      selected <- stats::step(initial, scope = scope, direction = direction, k = penalty, trace = 1)
      print(selected$anova)
      print(coef(selected))
      print(logLik(selected))
      print(predict(selected, newdata = if (family_name == "linear") d[1:4, ] else b[c(1,21,41,61), ],
                    type = "response"))
    }
  }
}

reduced <- lm(Y ~ A+B, d, na.action = na.fail)
full <- update(reduced, . ~ .+C)
k <- attr(logLik(reduced), "df")
cat("\nA+B AICc", AIC(reduced) + 2*k*(k+1)/(nobs(reduced)-k-1), "\n")
print(anova(reduced, full))
