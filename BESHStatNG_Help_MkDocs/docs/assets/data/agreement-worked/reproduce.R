# Standalone R reproduction from the adjacent CSV files.
args <- commandArgs(trailingOnly = FALSE)
file_arg <- grep("^--file=", args, value = TRUE)[1]
folder <- dirname(normalizePath(sub("^--file=", "", file_arg)))
emit <- function(case, ...) {
    values <- list(...)
    for (name in names(values))
        cat(sprintf("%s.%s\t%.17g\n", case, name, values[[name]]))
}

pb <- read.csv(file.path(folder, "passing-bablok.csv"))
for (grouped in c(FALSE, TRUE)) {
    pairs <- combn(seq_len(nrow(pb)), 2)
    i <- pairs[1, ]; j <- pairs[2, ]
    if (grouped) {
        keep <- pb$group[i] != pb$group[j]
        i <- i[keep]; j <- j[keep]
    }
    dx <- pb$reference[j] - pb$reference[i]
    stopifnot(all(dx != 0))
    slopes <- (pb$test[j] - pb$test[i]) / dx
    slopes <- sort(slopes[slopes != -1])
    shift <- sum(slopes < -1)
    m <- length(slopes)
    rank_var <- function(n) choose(n, 2) + 2*choose(n, 3)/3
    variance <- rank_var(nrow(pb))
    if (grouped) variance <- variance - sum(rank_var(table(pb$group)))
    a <- round((m - qnorm(.975)*sqrt(variance))/2)
    b <- m - a + 1
    stopifnot(a + shift >= 1, b + shift <= m)
    ranks <- if (m %% 2) (m + 1)/2 else c(m/2, m/2 + 1)
    slope <- mean(slopes[ranks + shift])
    lo <- slopes[a + shift]; hi <- slopes[b + shift]
    intercept <- function(slope) median(pb$test - slope*pb$reference)
    emit(if (grouped) "pb.grouped" else "pb.classical", pairs = m, slope = slope,
         slope_lower = lo, slope_upper = hi, intercept = intercept(slope),
         intercept_lower = intercept(hi), intercept_upper = intercept(lo))
}

icc <- as.matrix(read.csv(file.path(folder, "icc.csv")))
n <- nrow(icc); k <- ncol(icc); alpha <- .05
x <- icc - mean(icc)
row <- rowMeans(x); column <- colMeans(x)
b <- k * sum(row^2)/(n - 1)
c <- n * sum(column^2)/(k - 1)
within <- sum((x-row)^2)/(n*(k-1))
residual <- sum(sweep(x-row, 2, column)^2)/((n-1)*(k-1))
emit("icc.anova", target=b, rater=c, within=within, residual=residual)
for (model in 1:3) {
    e <- if (model == 1) within else residual
    df <- (if (model == 1) n else n-1)*(k-1)
    f <- b/e
    ratios <- c(f, f/qf(c(alpha/2,1-alpha/2), n-1, df, lower.tail=FALSE))
    adjustment <- if (model == 2) (c/e-1)/n else 0
    component <- if (model == 2) max(0, (c-e)/n) else 0
    variance <- e + component
    contribution <- if (component > 0) (2*c^2/(k-1)+2*e^2/df)/n^2 else 0
    rc_df <- 2*variance^2/(2*e^2/df+contribution)
    for (avg in c(FALSE, TRUE)) {
        offset <- if (avg) adjustment else k-1+k*adjustment
        limits <- (ratios-1)/(ratios+offset)
        sem <- sqrt(variance/(if (avg) k else 1))
        rc <- sqrt(2)*qnorm(1-alpha/2)*sem
        emit(paste0("icc.", model, if (avg) "k" else "1"),
             estimate=limits[1], lower=limits[2], upper=limits[3],
             sem=sem, rc=rc, rc_lower=rc*sqrt(rc_df/qchisq(alpha/2,rc_df,lower.tail=FALSE)),
             rc_upper=rc*sqrt(rc_df/qchisq(1-alpha/2,rc_df,lower.tail=FALSE)))
    }
}

# Corrective cases. The existing CSV examples above remain unchanged.
corrective_pb <- function(x, y) {
    pairs <- combn(seq_along(x), 2)
    dx <- diff(matrix(x[pairs], nrow=2))
    dy <- diff(matrix(y[pairs], nrow=2))
    keep <- dx != 0 | dy != 0
    slopes <- ifelse(dx[keep] == 0, Inf, dy[keep] / dx[keep])
    slopes <- sort(slopes[slopes != -1])
    k <- sum(slopes < -1); m <- length(slopes); n <- length(x)
    w <- qnorm(.975)*sqrt(n*(n-1)*(2*n+5)/18)
    k1 <- round((m-w)/2)
    indices <- if (m %% 2) (m+1)/2 else c(m/2,m/2+1)
    b <- mean(slopes[indices+k])
    lo <- slopes[k1+k]; hi <- slopes[m-k1+1+k]
    c(b=b, a=median(y-b*x), lo=lo, hi=hi)
}
x <- -19:-12; y <- c(2,5,5,8,7,10,9,13)
pb <- corrective_pb(x,y)
emit("corrective.pb.negative", slope=pb["b"], intercept=pb["a"], lower=median(y-pb["lo"]*x),
     upper=median(y-pb["hi"]*x))
x <- c(1,1,1,1,2,3,4,5); y <- c(3,4,5,6,6,8,10,12)
pb <- corrective_pb(x,y)
emit("corrective.pb.vertical", slope=pb["b"], intercept=pb["a"], slope_lower=pb["lo"],
     slope_upper_unbounded=is.infinite(pb["hi"]), intercept_upper=median(y-pb["lo"]*x))
target <- 1/2; error <- 4/3; offset <- -error/4
emit("corrective.icc.pole", estimate=(target-error)/(target+offset),
     interval_unavailable=target/qf(.975,3,3) <= -offset)
x <- rbind(c(100000000,100000004,100000009),c(100000001,100000005,100000010),
           c(100000002,100000006,100000011),c(100000003,100000007,100000012.00000003))
x <- x - x[1, 1]; n <- nrow(x); k <- ncol(x)
row <- rowMeans(x)
target <- k*sum((row-mean(row))^2)/(n-1)
within <- sum((x-row)^2)/(n*(k-1))
contrast <- sweep(sweep(x,1,x[,1]),2,x[1,]-x[1,1])
errors <- sweep(sweep(contrast,1,rowMeans(contrast)),2,colMeans(contrast)-mean(contrast))
residual <- sum(errors^2)/((n-1)*(k-1))
emit("corrective.icc.small_residual", residual=residual, rc=qnorm(.975)*sqrt(2*residual),
     icc11=(target-within)/(target+(k-1)*within), icc1k=(target-within)/target)
