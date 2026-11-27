# Independent engine calls only; no reference implementation source is copied.
args <- commandArgs(trailingOnly=TRUE)
input <- read.csv(args[1], stringsAsFactors=FALSE)
rows <- lapply(seq_len(nrow(input)), function(i) {
  row <- input[i, ]
  start <- proc.time()[[3]]
  value <- if (row$kind == "critical") qtukey(1-row$input, row$k, Inf) else
    ptukey(row$input, row$k, Inf, lower.tail=FALSE)
  # Direct upper-tail qtukey also records subtraction/endpoint limitations.
  direct <- if (row$kind == "critical") qtukey(row$input, row$k, Inf, lower.tail=FALSE) else NA_real_
  data.frame(kind=row$kind, k=row$k, input=row$input, value=value,
             direct_upper_quantile=direct, seconds=proc.time()[[3]]-start)
})
write.csv(do.call(rbind, rows), args[2], row.names=FALSE)
cat(R.version.string, "\nstats ", as.character(packageVersion("stats")), "\n")
cat("PMCMRplus installed: ", requireNamespace("PMCMRplus", quietly=TRUE), "\n")
if (requireNamespace("PMCMRplus", quietly=TRUE)) {
  x <- matrix(rep(1:4, each=12), nrow=12)
  print(PMCMRplus::frdAllPairsNemenyiTest(x))
}

# Adjudication uses a distinct base-R adaptive quadrature of the defining
# maximum-conditioned normal probability, not ptukey or translated Core code.
if (length(args) >= 3) {
  logComplement <- function(x) ifelse(x < -log(2), log1p(-exp(x)), log(-expm1(x)))
  probability <- function(q, k, upper=TRUE) {
    if (q == 0) return(if (upper) 0 else -Inf)
    logIntegrand <- function(x) {
      if (!upper && q < .01) {
        interval <- vapply(x, function(point) integrate(function(t) dnorm(point-q*t),
                            0, 1, rel.tol=1e-12, abs.tol=1e-100)$value, numeric(1))
        return(log(k)+dnorm(x, log=TRUE)+(k-1)*(log(q)+log(interval)))
      }
      a <- pnorm(x, log.p=TRUE)
      ratio <- pnorm(x-q, log.p=TRUE)-a
      conditional <- if (upper) log(-expm1((k-1)*logComplement(ratio))) else (k-1)*logComplement(ratio)
      log(k)+dnorm(x, log=TRUE)+(k-1)*a+conditional
    }
    center <- if (upper) q/2 else q/2
    scale <- max(logIntegrand(seq(-12, max(14, center+12), length.out=301)))
    value <- integrate(function(x) exp(logIntegrand(x)-scale), -12, max(14, center+12),
                       rel.tol=2e-10, abs.tol=2e-12, subdivisions=1000L, stop.on.error=TRUE)
    log(value$value)+scale
  }
  adjudicated <- lapply(seq_len(nrow(input)), function(i) {
    row <- input[i, ]
    cat("adjudicating", row$kind, row$k, format(row$input,digits=17), "\n")
    start <- proc.time()[[3]]
    if (row$kind == "critical") {
      upper <- row$input <= .5
      target <- log(if (upper) row$input else 1-row$input)
      value <- uniroot(function(q) probability(q, row$k, upper)-target,
                       c(1e-9, 60), tol=1e-10)$root
    } else value <- exp(probability(row$input, row$k))
    data.frame(kind=row$kind,k=row$k,input=row$input,value=value,seconds=proc.time()[[3]]-start)
  })
  write.csv(do.call(rbind, adjudicated), args[3], row.names=FALSE)
}

if (length(args) >= 4) {
  cases <- list(worked=rbind(c(1,2,3),c(4,4,1),c(9,2,2),c(5,5,5)),
                missing=rbind(c(1,2,3),c(9,2,2),c(5,5,5)),
                identical=rbind(c(1,1,1),c(2,2,2),c(3,3,3)),
                equal=rbind(c(1,2,3),c(2,3,1),c(3,1,2)),
                four=outer(0:11,1:4,"+"),
                mixed=matrix(rep(c(1,1,3,4,1,2,2,4),6),ncol=4,byrow=TRUE))
  pairs <- list()
  for (name in names(cases)) {
    x <- cases[[name]]
    r <- t(apply(x,1,rank,ties.method="average"))
    b <- nrow(x); k <- ncol(x); sums <- colSums(r)
    for (alpha in c(.05,.01)) {
      scale <- sqrt(k*(k+1)/(12*b)); qc <- qtukey(1-alpha,k,Inf)
      for (i in 1:(k-1)) for (j in (i+1):k) {
        d <- (sums[i]-sums[j])/b; q <- abs(d)/scale
        pairs[[length(pairs)+1]] <- data.frame(case=name,blocks=b,k=k,alpha=alpha,i=i,j=j,
          difference=d,q=q,p=ptukey(q,k,Inf,lower.tail=FALSE),cd=qc*scale,qcritical=qc,reject=abs(d)>qc*scale)
      }
    }
  }
  write.csv(do.call(rbind,pairs),args[4],row.names=FALSE)
}
