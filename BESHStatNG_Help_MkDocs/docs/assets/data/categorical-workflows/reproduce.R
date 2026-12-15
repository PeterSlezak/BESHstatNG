# Independent worked categorical calculations. Base R only.
script <- grep("^--file=", commandArgs(), value=TRUE)
folder <- if (length(script)) dirname(sub("^--file=", "", script[1])) else "."
data <- read.csv(file.path(folder,"worked-counts.csv"), colClasses="character")
alpha <- .05
q <- qnorm(1-alpha/2)

records <- function(workflow, example, stratum="") {
  data[data$workflow == workflow & data$example == example & data$stratum == stratum, ]
}

table_from <- function(workflow, example, stratum="") {
  cells <- records(workflow, example, stratum)
  rows <- unique(cells$row)
  cols <- unique(cells$column)
  if (nrow(cells) != length(rows)*length(cols) || anyDuplicated(cells[, c("row", "column")]))
    stop("Missing or repeated table cell")
  result <- matrix(0, length(rows), length(cols), dimnames=list(rows,cols))
  result[cbind(match(cells$row,rows),match(cells$column,cols))] <- as.numeric(cells$count)
  result
}

output <- function(section,...) {
  values <- c(...)
  cat(sprintf("%s.%s\t%.16g\n",section,names(values),values),sep="")
}

expected <- function(tab) outer(rowSums(tab),colSums(tab))/sum(tab)

pearson <- function(tab) {
  e <- expected(tab)
  sum((tab[e>0]-e[e>0])^2/e[e>0])
}

fisher <- function(tab) {
  a <- tab[1,1]
  rows <- rowSums(tab)
  cols <- colSums(tab)
  support <- max(0,cols[1]-rows[2]):min(rows[1],cols[1])
  p <- dhyper(support,rows[1],rows[2],cols[1])
  weights <- choose(rows[1], support)*choose(rows[2], cols[1]-support)
  eligible <- weights <= weights[support==a]
  c(observed_mass=p[support==a],inclusive_lower=sum(p[support<=a]),inclusive_upper=sum(p[support>=a]),
    exact_two_sided_reference=fisher.test(tab)$p.value,
    filtered_one_sided=min(sum(p[support<=a & eligible]),sum(p[support>=a & eligible])))
}

cornfield <- function(tab) {
  rows <- rowSums(tab)
  c1 <- colSums(tab)[1]
  support <- max(0,c1-rows[2]):min(rows[1],c1)
  a <- tab[1,1]
  logs <- lchoose(rows[1],support)+lchoose(rows[2],c1-support)
  tail <- function(theta,upper) {
    logweights <- logs+theta*(support-a)
    w <- exp(logweights-max(logweights))
    beyond <- if (upper) support>a else support<a
    (sum(w[beyond])+w[support==a]/2)/sum(w)
  }
  root <- function(upper) exp(uniroot(function(z) tail(z,upper)-alpha/2,c(-60,60),tol=1e-14)$root)
  c(root(TRUE),root(FALSE))
}

two_sided_binomial <- function(x,n) min(1,2*pbinom(min(x,n-x),n,.5))

wilson <- function(x,n) {
  p <- x/n
  denominator <- 1+q^2/n
  center <- (p+q^2/(2*n))/denominator
  radius <- q*sqrt(p*(1-p)/n+(q/(2*n))^2)/denominator
  c(center-radius,center+radius)
}

newcombe <- function(x,n,y,m,phi=0) {
  p1 <- x/n
  p2 <- y/m
  d <- p1-p2
  ci1 <- wilson(x,n)
  ci2 <- wilson(y,m)
  width <- function(a,b) sqrt(a^2+b^2-2*phi*a*b)
  c(d,d-width(p1-ci1[1],ci2[2]-p2),d+width(ci1[2]-p1,p2-ci2[1]))
}

for (name in c("ordinary","fisher-classic-reference","fisher-tie-reference","fisher-filtered-tail")) {
  do.call(output,c(list(paste0("two_by_two.",name)),as.list(fisher(table_from("2x2",name)))))
}
tab <- table_from("2x2","ordinary")
a <- tab[1,1]; b <- tab[1,2]; c <- tab[2,1]; d <- tab[2,2]
or <- a*d/(b*c)
rr <- (a/(a+c))/(b/(b+d))
woolf <- q*sqrt(sum(1/tab))
wald <- q*sqrt(c/(a*(a+c))+d/(b*(b+d)))
corn <- cornfield(tab)
chi <- pearson(tab)
output("two_by_two.ordinary", chi_square=chi,pearson_p=pchisq(chi,1,lower.tail=FALSE),
       sample_odds_ratio=or,odds_woolf_lower=or*exp(-woolf),odds_woolf_upper=or*exp(woolf),
       odds_cornfield_lower=corn[1],odds_cornfield_upper=corn[2],
       column_risk_ratio=rr,risk_wald_lower=rr*exp(-wald),risk_wald_upper=rr*exp(wald),
       paired_discordant_ratio=b/c,paired_p=two_sided_binomial(b,b+c))

counts <- as.numeric(records("proportions","single")$count)
n <- counts[1]; x <- counts[2]
w <- wilson(x,n)
output("proportions.single",rate=x/n,lower=w[1],upper=w[2],exact_binomial_p=two_sided_binomial(x,n))
counts <- as.numeric(records("proportions","independent")$count)
n <- counts[1]; x <- counts[2]; m <- counts[3]; y <- counts[4]
ci <- newcombe(x,n,y,m)
output("proportions.independent",first_rate=x/n,second_rate=y/m,contrast=ci[1],lower=ci[2],upper=ci[3])
for (name in c("noninferiority-tail","equivalence-tail","equivalence-containment")) {
  counts <- as.numeric(records("proportions",name)$count)
  n <- counts[1]; x <- counts[2]; m <- counts[3]; y <- counts[4]
  p <- x/n; q_exp <- y/m
  se <- sqrt(p*(1-p)/n+q_exp*(1-q_exp)/m)
  margin <- if (name=="equivalence-containment") .3 else .1
  lower <- pnorm((q_exp-p+margin)/se,lower.tail=FALSE)
  if (name=="noninferiority-tail") {
    output(paste0("proportions.",name),lower_p=lower)
  } else {
    upper <- pnorm((margin-(q_exp-p))/se,lower.tail=FALSE)
    output(paste0("proportions.",name),lower_p=lower,upper_p=upper,combined_p=max(lower,upper))
  }
}
counts <- as.numeric(records("proportions","paired")$count)
n <- counts[1]; x <- counts[2]; y <- counts[3]; both <- counts[4]
first <- x+both; second <- y+both; neither <- n-x-y-both
denom <- sqrt(first*(n-first)*second*(n-second))
det <- both*neither-x*y
phi <- if (!denom) 0 else (if (det>=0) max(0,det-n/2) else det)/denom
ci <- newcombe(first,n,second,n,phi)
output("proportions.paired",neither=neither,first_rate=first/n,second_rate=second/n,
       contrast=ci[1],lower=ci[2],upper=ci[3],exact_discordant_p=two_sided_binomial(x,x+y))

tab <- table_from("rxc","ordered")
n <- sum(tab)
stat <- pearson(tab)
cols <- colSums(tab)
# Conditional on the fixed margins in a 2-by-K table, enumerate just the first row.
support <- as.matrix(expand.grid(lapply(cols, function(m) 0:m)))
support <- support[rowSums(support)==sum(tab[1,]),,drop=FALSE]
weights <- apply(support,1,function(row) prod(choose(cols,row)))
observed <- prod(choose(cols,tab[1,]))
output("rxc.ordered",chi_square=stat,df=2,pearson_p=pchisq(stat,2,lower.tail=FALSE),
       cramers_v=sqrt(stat/n),phi=sqrt(stat/n),contingency=sqrt(stat/(stat+n)),
       observed_mass=observed/sum(weights),exact_ffh_reference=sum(weights[weights<=observed])/sum(weights))
groups <- seq_along(cols)-1
p <- sum(tab[1,])/n
center <- sum(groups*cols)/n
linear <- sum(groups*(tab[1,]-cols*p))^2/(p*(1-p)*sum(cols*(groups-center)^2))
departure <- stat-linear
output("rxc.trend", linear=linear,linear_p=pchisq(linear,1,lower.tail=FALSE),
       departure=departure,departure_p=pchisq(departure,1,lower.tail=FALSE))
tied <- table_from("rxc","ffh-tied")
mass <- prod(choose(colSums(tied),tied[1,]))/choose(sum(tied),sum(tied[1,]))
output("rxc.ffh-tied",observed_mass=mass,exact_ffh_reference=fisher.test(tied)$p.value)
near <- table_from("rxc","ffh-near-tie")
sizes <- colSums(near)
# A first row of two observations has six possible allocations.
support <- as.matrix(expand.grid(0:2,0:2,0:2))
support <- support[rowSums(support)==2,,drop=FALSE]
stopifnot(nrow(support)==6, all(sizes>=2))
weights <- apply(support,1,function(row) prod(choose(sizes,row)))
threshold <- prod(choose(sizes,near[1,]))
output("rxc.ffh-near-tie",observed_mass=threshold/sum(weights),
       exact_ffh_reference=sum(weights[weights<=threshold])/sum(weights))
gapped <- table_from("rxc","empty-trend")
sizes <- colSums(gapped)
scores <- seq_along(sizes)-1
probability <- sum(gapped[1,])/sum(gapped)
center <- sum(scores*sizes)/sum(sizes)
trend <- sum(scores*(gapped[1,]-sizes*probability))^2/(probability*(1-probability)*sum(sizes*(scores-center)^2))
departure <- pearson(gapped)-trend
output("rxc.empty-trend",linear=trend,linear_p=pchisq(trend,1,lower.tail=FALSE),
       departure=departure,departure_p=pchisq(departure,sum(sizes>0)-2,lower.tail=FALSE))

# Signed contributions from each possible pair of occupied cells.
indices <- which(tab>=0,arr.ind=TRUE)
r <- indices[,1]; col <- indices[,2]; weights <- tab[indices]
delta_r <- outer(r,r,function(x,y) y-x)
delta_c <- outer(col,col,function(x,y) y-x)
pairs <- outer(weights,weights)
pairs[!upper.tri(pairs)] <- 0
cross <- delta_r*delta_c
signed <- sum(sign(cross)*pairs)
row_distinct <- sum(pairs[delta_r!=0])
col_distinct <- sum(pairs[delta_c!=0])
comparable <- sum(pairs[cross!=0])
influences <- drop(sign(cross)%*%weights)
null_variance <- sum(weights*(influences-2*signed/n)^2)
somers_variance <- sum(weights*(row_distinct*influences-signed*(n-rowSums(tab)[r]))^2)
k <- min(dim(tab))
scales <- c(sqrt(row_distinct*col_distinct),(k-1)*n^2/(2*k),comparable,row_distinct)
stderrs <- c(sqrt(null_variance)/scales[1:3],sqrt(somers_variance)/row_distinct^2)
estimates <- signed/scales
lo <- estimates-q*stderrs
hi <- estimates+q*stderrs
for (j in seq_along(estimates)) {
  name <- c("tau_b","tau_c","gamma","somers_d")[j]
  output(paste0("rxc.ordinal.",name),estimate=estimates[j],lower=lo[j],upper=hi[j])
}
output("rxc.ordinal",common_axis_min=min(-1,lo),common_axis_max=max(1,hi))

for (name in c("stacked","below-half","original-margins")) {
  strata <- unique(data$stratum[data$workflow=="mantel-haenszel" & data$example==name])
  S <- V <- R <- Q <- s1 <- s2 <- s3 <- 0
  for (i in seq_along(strata)) {
    tab <- table_from("mantel-haenszel",name,strata[i])
    if (any(rowSums(tab)==0) || any(colSums(tab)==0)) {
      output(paste("mantel",name,paste0("stratum_",i),sep="."),included=0)
      next
    }
    if (any(tab==0)) tab <- tab+.5
    a <- tab[1,1]; b <- tab[1,2]; c <- tab[2,1]; d <- tab[2,2]
    n <- sum(tab)
    delta <- a-(a+b)*(a+c)/n
    variance <- (a+b)*(a+c)*(b+d)*(c+d)/(n^2*(n-1))
    u <- a*d/n; v <- b*c/n
    p <- (a+d)/n; complement <- (b+c)/n
    S <- S+delta; V <- V+variance; R <- R+u; Q <- Q+v
    s1 <- s1+p*u; s2 <- s2+p*v+complement*u; s3 <- s3+complement*v
    output(paste("mantel",name,paste0("stratum_",i),sep="."),score=delta,variance=variance,
           or_numerator=u,or_denominator=v)
  }
  statistic <- max(0,abs(S)-.5)^2/V
  odds <- R/Q
  width <- q*sqrt((s1/R^2+s2/(R*Q)+s3/Q^2)/2)
  output(paste0("mantel.",name),score=S,variance=V,chi_square=statistic,p=pchisq(statistic,1,lower.tail=FALSE),
         pooled_odds_ratio=odds,lower=odds*exp(-width),upper=odds*exp(width))
}
