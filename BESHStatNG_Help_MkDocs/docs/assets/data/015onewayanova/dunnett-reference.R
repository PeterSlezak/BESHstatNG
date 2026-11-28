# Independent direct-radius integration (production uses log radius).
args <- commandArgs(TRUE)
options(warn=1, digits=17)
cat(R.version.string, '\n')
C <- c(8,9,10,11,12); A <- c(11,12,13,14); B <- 7:12; D <- 13:19
groups <- list(A=A,C=C,B=B,D=D)
dat <- data.frame(y=unlist(groups), g=factor(rep(names(groups),lengths(groups))))
fit <- aov(y~g, dat); nu <- df.residual(fit); mse <- deviance(fit)/nu
cat('df',nu,'mse',mse,'means',sapply(groups,mean),'\n')
H <- function(q, n, nc, df, tol=2e-10) {
  if(q==0) return(1)
  lam <- sqrt(n/(n+nc)); a <- sqrt(nc/(n+nc))
  # x=q*sqrt(V/df). Conditional exceedance integrated directly, never 1-CDF.
  fz <- function(x) {
    vapply(x,function(b) {
      zfun <- function(z) {
        vapply(z, function(zz) {
          outside <- pnorm((-b-lam*zz)/a)+pnorm((lam*zz-b)/a)
          -expm1(sum(log1p(-pmin(1,outside)))) * 2*dnorm(zz)
        }, 0.0)
      }
      integrate(zfun,0,12,rel.tol=tol/10,abs.tol=1e-32,subdivisions=1000,stop.on.error=TRUE)$value
    }, 0.0)
  }
  upper <- min(24, q*sqrt(qchisq(1-1e-15,df)/df))
  f <- function(x) {
    r <- x/q
    ld <- log(2)+df/2*log(df/2)-lgamma(df/2)+(df-1)*log(r)-df*r*r/2-log(q)
    ld[x==0] <- if(df==1) log(sqrt(2/pi)/q) else -Inf
    fz(x)*exp(ld)
  }
  # Explicit subintervals prevent missing high-df concentration or tiny tails.
  breaks <- sort(unique(c(0,upper, pmin(upper,pmax(0,q*c(.5,.8,.95,1,1.05,1.2,2))),seq(0,upper,length.out=17))))
  parts <- lapply(seq_len(length(breaks)-1),function(i) integrate(f,breaks[i],breaks[i+1],rel.tol=tol,abs.tol=1e-30,subdivisions=500,stop.on.error=TRUE))
  value <- sum(vapply(parts,`[[`,0.0,'value')); error <- sum(vapply(parts,`[[`,0.0,'abs.error'))
  attr(value,'error') <- error
  value
}
n <- lengths(groups); treatments <- c(1,3,4)
out <- data.frame()
for(alpha in c(.05,.01)) {
  critical <- uniroot(function(q) H(q,n[treatments],n[2],nu)-alpha,c(qt(1-alpha/2,nu),qt(1-alpha/6,nu)),tol=1e-9)$root
  for(j in treatments) {
    diff <- mean(groups[[j]])-mean(C); se <- sqrt(mse*(1/n[j]+1/n[2])); tt <- diff/se
    p <- H(abs(tt),n[treatments],n[2],nu)
    out <- rbind(out,data.frame(alpha=alpha,treatment=names(groups)[j],df=nu,mse=mse,estimate=diff,se=se,t=tt,critical=critical,p=p,p_error=attr(p,'error'),lower=diff-critical*se,upper=diff+critical*se,reject=abs(tt)>critical))
  }
}
write.csv(out,args[1],row.names=FALSE)
print(out)
