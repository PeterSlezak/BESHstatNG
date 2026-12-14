args <- commandArgs(trailingOnly = TRUE)
csv <- if (length(args)) args[1] else "missing-pairs.csv"
source <- read.csv(csv)
run <- function(label, first, xrows, second, yrows) {
    rows <- sort(intersect(xrows, yrows))
    x <- first[match(rows, xrows)]
    y <- second[match(rows, yrows)]
    keep <- is.finite(x) & is.finite(y)
    rows <- rows[keep]
    x <- x[keep]
    y <- y[keep]
    differences <- x - y
    test <- t.test(x, y, paired = TRUE)
    sw <- if (length(differences) >= 3) shapiro.test(differences) else NULL
    cat(label, paste(rows, collapse = ","), paste(differences, collapse = ","),
        length(rows), mean(differences), sd(differences), sd(differences) / sqrt(length(rows)),
        test$parameter, test$statistic, test$p.value,
        if (is.null(sw)) NA else sw$statistic,
        if (is.null(sw)) NA else sw$p.value, sep = "\t")
    cat("\n")
}
options(digits = 17)
cat(R.version.string, "\n")
cat("fixture\trows\tdifferences\tn\tmean\tsd\tse\tdf\tt\tp\tsw_w\tsw_p\n")
run("missing", source$Before, 21:26, source$After, 21:26)
run("overlap", c(999,888,9,13,15,20), 20:25, c(8,14,12,17,777,666), 22:27)
run("whole_column", c(10,NA,20,30), 2:5, c(8,6,NA,21), 2:5)
run("outlier", c(11,12,13,14,60), 31:35, rep(10,5), 31:35)
run("swapped", source$After, 21:26, source$Before, 21:26)
