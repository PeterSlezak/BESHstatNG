# Reproduce the sizing examples with base R.


pair_estimate <- function(effect, sigma, alpha_tail, beta, kappa = NA_real_) {
    allocation <- if (is.na(kappa)) 1 else 1 + 1 / kappa
    scaled <- allocation * (sigma / effect)^2
    control <- function(n) if (is.na(kappa)) 0 else floor(kappa * n)
    fits <- function(n) n + control(n) <= .Machine$integer.max
    passes <- function(n) {
        degrees <- if (is.na(kappa)) n - 1 else n * (1 + kappa) - 2
        if (degrees <= 0 || (!is.na(kappa) && (control(n) == 0 || n + control(n) <= 2))) return(FALSE)
        critical <- qt(c(alpha_tail, beta), degrees, lower.tail = FALSE)
        n > scaled * sum(critical)^2
    }
    lower <- 1
    upper <- .Machine$integer.max + 1
    while (lower < upper) {
        candidate <- floor((lower + upper) / 2)
        if (!fits(candidate) || passes(candidate)) upper <- candidate
        else lower <- candidate + 1
    }
    if (!fits(lower) || !passes(lower)) stop("No qualifying design within the supported integer range")
    if (lower > 1) stopifnot(!passes(lower - 1))
    if (is.na(kappa)) return(c(NumberOfPairs = lower))
    c(NumberOfControls = control(lower), NumberOfExperimental = lower)
}

count_estimate <- function(pc, pe, kappa, tail, beta, offset = 0, shifted = FALSE) {
    d <- abs(pe - pc - offset)
    h0_fraction <- if (shifted) pc + offset else pe
    allocation <- c(kappa, 1)
    pool <- sum(c(pc, h0_fraction) * allocation) / sum(allocation)
    equal_null <- pool * (1 - pool) * sum(1 / allocation)
    alt_variance <- sum(c(pc, pe) * (1 - c(pc, pe)) / allocation)
    z <- qnorm(c(tail, beta), lower.tail = FALSE)
    n <- ceiling((sum(z * sqrt(c(equal_null, alt_variance))) / d)^2)
    # Solve y^2 - sqrt(n)y - (1/kappa + 1)/(2d) = 0 for y = sqrt(n_corrected).
    root <- polyroot(c(-sum(1 / allocation) / (2 * d), -sqrt(n), 1))
    corrected <- ceiling(max(Re(root))^2)
    conv <- if (shifted) ceiling else floor
    c(UncorrectedNumberOfControls = conv(n * kappa), UncorrectedNumberOfExperimental = n,
      CorrectedNumberOfControls = conv(corrected * kappa), CorrectedNumberOfExperimental = corrected)
}

calculate <- function(method, x, alpha, beta) {
    if (method == "PairedTTest") return(pair_estimate(x[1], x[2], alpha / 2, beta))
    if (method == "UnpairedTTest") return(pair_estimate(x[1], x[2], alpha / 2, beta, x[3]))
    if (grepl("UnpairedTTest", method)) {
        lower <- pair_estimate(x[2] + x[1], x[3], alpha, beta, x[4])
        if (startsWith(method, "NonInferiority")) return(lower)
        upper <- pair_estimate(x[2] - x[1], x[3], alpha, beta, x[4])
        maxima <- pmax(lower, upper)
    } else if (method == "SingleProportion") {
        continuous <- x[1] * (1 - x[1]) * (sum(qnorm(c(alpha / 2, beta), lower.tail = FALSE)) / (x[1] - x[2]))^2
        return(c(NumberOfSubjects = ceiling(continuous)))
    } else if (method == "IndependentProportions") {
        return(count_estimate(x[1], x[2], x[3], alpha / 2, beta))
    } else {
        lower <- count_estimate(x[1], x[2], x[4], alpha, beta, -x[3], TRUE)
        if (startsWith(method, "NonInferiority")) return(lower)
        upper <- count_estimate(x[2], x[1], 1 / x[4], alpha, beta, -x[3], TRUE)[c(2, 1, 4, 3)]
        names(upper) <- names(lower)
        maxima <- pmax(lower, upper)
    }
    c(maxima, setNames(lower, paste0("LowerBound", names(lower))),
      setNames(upper, paste0("UpperBound", names(upper))))
}

args <- commandArgs(trailingOnly = TRUE)
script <- sub("^--file=", "", grep("^--file=", commandArgs(), value = TRUE)[1])
default_path <- file.path(dirname(normalizePath(script)), "worked-sizing.csv")
inputs <- read.csv(if (length(args)) args[1] else default_path, check.names = FALSE,
                   colClasses = "character", na.strings = "")
for (i in seq_len(nrow(inputs))) {
    row <- inputs[i, ]
    values <- as.numeric(unlist(row[paste0("input_value_", 1:4)]))
    result <- calculate(row$variant, values, as.numeric(row$alpha), as.numeric(row$beta))
    for (prefix in c("", "Uncorrected", "Corrected")) {
        control <- paste0(prefix, "NumberOfControls")
        if (control %in% names(result)) {
            total <- result[control] + result[paste0(prefix, "NumberOfExperimental")]
            names(total) <- paste0(prefix, "TotalSubjects")
            result <- c(result, total)
        }
    }
    for (name in names(result)) {
        if (is.na(row[[name]]) || as.numeric(row[[name]]) != result[[name]]) stop(paste(row$case, name))
    }
    if (startsWith(row$variant, "Equivalence")) {
        prefixes <- if (row$variant == "EquivalenceUnpairedTTest") c("NumberOfControls", "NumberOfExperimental") else
            c("CorrectedNumberOfControls", "CorrectedNumberOfExperimental")
        lower <- sum(result[paste0("LowerBound", prefixes)])
        upper <- sum(result[paste0("UpperBound", prefixes)])
        driver <- if (lower >= upper) "Lower bound" else "Upper bound"
        if (driver != row$DrivingBound) stop(paste(row$case, "driving bound"))
    }
    cat(paste(row$case, paste(names(result), result, sep = "=", collapse = ", ")), "
")
}
stopifnot(length(unique(inputs$variant)) == 8)
cat("Verified", nrow(inputs), "scenarios
")
