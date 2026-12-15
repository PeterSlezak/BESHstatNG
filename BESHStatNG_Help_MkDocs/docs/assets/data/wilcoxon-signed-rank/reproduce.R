# Run with Rscript. The worked examples are small enough to enumerate signs.
script <- sub("^--file=", "", grep("^--file=", commandArgs(), value=TRUE))
data <- read.csv(file.path(dirname(script), "worked-pairs.csv"))
cat("scenario,rows,n,m,wplus,z,normal_p,exact_two,exact_lower,exact_upper,hl,lower,upper,attained,sign_p\n")
for (scenario in unique(data$scenario)) {
    pairs <- data[data$scenario == scenario & is.finite(data$first) & is.finite(data$second), ]
    difference <- pairs$first - pairs$second
    n <- length(difference)
    nonzero <- difference[difference != 0]
    m <- length(nonzero)
    walsh <- sort(unlist(lapply(seq_len(n), function(i) (difference[i] + difference[i:n]) / 2)))
    if (m == 0) {
        values <- c(n, m, 0, NA, 1, NA, NA, NA, median(walsh), NA, NA, NA, 1)
    } else {
        stopifnot(m <= 15)
        ranks <- 2 * rank(abs(nonzero), ties.method="average")
        observed <- sum(ranks[nonzero > 0])
        total <- sum(ranks)
        assignments <- as.matrix(expand.grid(rep(list(c(0, 1)), m)))
        distribution <- as.vector(assignments %*% ranks)
        deviation <- (observed - total / 2) / 2
        z <- sign(deviation) * max(0, abs(deviation) - 0.5) / sqrt(sum(ranks^2) / 16)
        p <- 2 * pnorm(-abs(z))
        exact <- c(mean(abs(2 * distribution - total) >= abs(2 * observed - total)),
                   mean(distribution <= observed), mean(distribution >= observed))
        lower <- upper <- attained <- NA
        if (n >= 4 && m == n && !anyDuplicated(ranks)) {
            indices <- 0:(total / 2)
            tails <- vapply(indices, function(k) mean(distribution <= 2 * k), numeric(1))
            accepted <- indices[tails <= 0.025]
            if (length(accepted)) {
                k <- max(accepted)
                lower <- walsh[k + 1]
                upper <- walsh[length(walsh) - k]
                attained <- 1 - 2 * tails[k + 1]
            }
        }
        sign.p <- binom.test(sum(nonzero > 0), m)$p.value
        values <- c(n, m, observed / 2, z, p, exact, median(walsh), lower, upper, attained, sign.p)
        native <- wilcox.test(difference, exact=FALSE, correct=TRUE, conf.int=TRUE)
        message(scenario, " installed R comparison, approximate p=", format(native$p.value, digits=17),
                ", CI=", paste(format(native$conf.int, digits=17), collapse=","))
    }
    cat(paste(c(scenario, paste(pairs$physical_row, collapse="|"), format(values, digits=17, trim=TRUE)), collapse=","), "\n", sep="")
}
