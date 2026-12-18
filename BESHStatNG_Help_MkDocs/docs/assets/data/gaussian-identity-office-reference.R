# Verify the same design with the independent R stats Gaussian GLM.
x <- 0:3
y <- c(1.5, 2, 4, 6.25)
o <- c(0.5, -1, 2, 0.25)
check <- function(w) {
    g <- glm(y ~ x, offset = o, weights = w, family = gaussian(link = "identity"),
             control = glm.control(epsilon = 1e-10, maxit = 50))
    print(coef(g))
    print(fitted(g))
    print(y - fitted(g))
    print(c(rss = deviance(g), scale = summary(g)$dispersion,
            prediction = predict(g, newdata = data.frame(x = 4, o = -2), type = "response")))
    print(vcov(g))
    print(hatvalues(g))
}
options(digits = 16)
check(rep(1, 4))
check(c(1, 2, 1, 2))
