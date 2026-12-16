# Reproduce the sample-moment Lin concordance worked example.
reference <- c(3, 5, 8, 9, 13, 16)
test <- c(4, 4, 9, 12, 10, 19)
alpha <- 0.05
null <- 0

n <- length(reference)
vx <- var(reference)
vy <- var(test)
cross <- cov(reference, test)
mean_difference <- mean(reference) - mean(test)
concordance <- 2 * cross / (vx + vy + mean_difference^2)
pearson <- cross / sqrt(vx * vy)
bias_correction <- 2 * sqrt(vx * vy) / (vx + vy + mean_difference^2)
location <- mean_difference / (vx * vy)^0.25
scale <- sqrt(vx / vy)

fisher <- atanh(concordance)
se_z <- 1 / sqrt(n - 3)
margin <- qnorm(1 - alpha / 2) * se_z
z <- (fisher - atanh(null)) / se_z
results <- c(pairs = n,
             ccc = concordance,
             pearson = pearson,
             bias_correction = bias_correction,
             location = location,
             scale = scale,
             ci_lower = tanh(fisher - margin),
             ci_upper = tanh(fisher + margin),
             z = z,
             two_sided_p = 2 * pnorm(abs(z), lower.tail = FALSE),
             plot_min = min(reference, test),
             plot_max = max(reference, test))
cat(sprintf("%s=%.17g", names(results), results), sep = "\n")
