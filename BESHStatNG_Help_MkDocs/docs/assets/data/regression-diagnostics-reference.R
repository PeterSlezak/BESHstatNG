x <- c(0, 1, 2, 3)
y <- c(1, 4, 4, 7)
model <- lm(y ~ x)
stopifnot(abs(sum(hatvalues(model)) - 2) < 1e-14)
stopifnot(abs(sum(residuals(model))) < 1e-14)
print(list(fitted = fitted(model), residuals = residuals(model),
           leverage = hatvalues(model), cooks = cooks.distance(model),
           predictions = predict(model, data.frame(x = c(4, 5)))), digits = 15)
