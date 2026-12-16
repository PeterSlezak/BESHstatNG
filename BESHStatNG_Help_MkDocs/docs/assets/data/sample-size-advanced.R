# Reproduce the five advanced sample-size examples using base R.
alpha <- 0.01
power <- 0.90
z <- qnorm(alpha / 2, lower.tail = FALSE) + qnorm(power)
events <- function(hr, variance, r2 = 0) {
  ceiling(z^2 / ((1 - r2) * variance * log(hr)^2))
}
shares <- function(ratio) c(ratio, 1) / (1 + ratio)
allocation <- shares(1.7)
event_fraction <- sum(allocation * c(0.57, 0.21))
d <- events(0.7, prod(allocation))
initial <- ceiling(d / event_fraction)
experimental <- ceiling(initial / 2.7)
control <- ceiling(1.7 * experimental)
stopifnot(all(c(d, initial, control, experimental, control + experimental) == c(502, 1150, 725, 426, 1151)))
cat(sprintf("Log-rank: %d events, fraction %.12g, initial %d, arms %d+%d\n",
            d, event_fraction, initial, control, experimental))
binary <- events(0.68, prod(shares(1.4)), 0.30)
continuous <- events(1.45, 0.65^2, 0.26)
stopifnot(binary == 588, ceiling(binary / 0.225) == 2614,
          continuous == 345, ceiling(continuous / 0.62) == 557)
cat(sprintf("Cox binary: %d events, 2614 subjects, or events only\n", binary))
cat(sprintf("Cox continuous: %d events, 557 subjects, or events only\n", continuous))
icc_power <- function(n) {
  k <- 5
  scale <- function(rho) 1 + k * rho / (1 - rho)
  df1 <- n - 1
  df2 <- n * (k - 1)
  pf(qf(alpha, df1, df2, lower.tail = FALSE) * scale(0.45) / scale(0.70),
     df1, df2, lower.tail = FALSE)
}
half_width <- function(n) {
  qt(alpha / 2, n - 1, lower.tail = FALSE) * 3.4 * sqrt(1 / n + 2.5758^2 / (2 * (n - 1)))
}
n <- which(icc_power(2:1000) >= power)[1] + 1
stopifnot(n == 39, icc_power(n - 1) < power)
cat(sprintf("ICC: %d subjects, power %.12f, previous %.12f\n", n, icc_power(n), icc_power(n - 1)))
pairs <- which(half_width(3:2000) <= 0.53)[1] + 2
stopifnot(pairs == 1184, half_width(pairs - 1) > 0.53)
cat(sprintf("LoA precision: %d pairs, half-width %.12f, previous %.12f\n",
            pairs, half_width(pairs), half_width(pairs - 1)))


# Corrective stress tests with the same direct tail and integer criteria.
a <- qnorm(.025, lower.tail = FALSE)
b <- qnorm(.20, lower.tail = FALSE)
for (row in list(c(300,.025,.99,1.01,1,3,2), c(4,.01,.8,1.864,18,43,23), c(2,.01,.975,2.568,81,211,82))) {
  target <- ((a+b)/log(row[1]))^2
  p <- shares(row[4])
  events <- ceiling(target/prod(p))
  e <- ceiling(ceiling(events/sum(p*row[2:3]))/(1+row[4]))
  repeat {
    control <- ceiling(row[4]*e)
    expected_events <- sum(c(control,e)*row[2:3])
    information <- expected_events*control*e/(control+e)^2
    if (expected_events >= events && information >= target) break
    e <- e+1
  }
  stopifnot(all(c(events,control,e)==row[5:7]))
  cat(sprintf("Log-rank verified allocation: %d events, %d+%d, power %.10f\n",
              events,control,e,pnorm(abs(log(row[1]))*sqrt(information)-a)))
}
miss_at <- function(n,r0,r1,m,alpha) {
  a <- (n-1)/2
  b <- n*(m-1)/2
  x <- qbeta(alpha,a,b,lower.tail=FALSE)
  y <- 1-x
  scale <- (1+(m-1)*r0)*(1-r1)/((1+(m-1)*r1)*(1-r0))
  pbeta(x*scale/(y+x*scale),a,b)
}
for (row in list(c(2,0,.6,536870913,.05,.2), c(7695,.5,.51,100000000,.05,.2),
                 c(42,0,.8,3,1e-18,.2), c(68,0,.8,3,.05,1e-18))) {
  miss <- miss_at(row[1],row[2],row[3],row[4],row[5])
  stopifnot(miss <= row[6],row[1]==2 || miss_at(row[1]-1,row[2],row[3],row[4],row[5]) > row[6])
  cat(sprintf("ICC boundary: %d subjects, miss %.12g\n",row[1],miss))
}
for (row in list(c(15,1,1.96,.05), c(11,5e199,1e200,.05), c(267,1,1.96,1e-18))) {
  width_ratio <- function(n) {
    terms <- c(1/sqrt(n),row[3]/sqrt(2*(n-1)))
    largest <- max(terms)
    qt(row[4]/2,n-1,lower.tail=FALSE)*largest*sqrt(sum((terms/largest)^2))
  }
  stopifnot(width_ratio(row[1]) <= row[2],row[2] < width_ratio(row[1]-1))
  cat(sprintf("LoA boundary: %d pairs, normalized width %.12g\n",row[1],width_ratio(row[1])))
}
