args <- commandArgs(TRUE)
if (length(args) >= 1) .libPaths(c(args[1], .libPaths()))
library(cmprsk)
library(survival)
options(digits=17)
out <- if (length(args) >= 2) args[2] else "fine-gray-reference"
dir.create(out, showWarnings=FALSE)
writeLines(capture.output(sessionInfo()),file.path(out,"R-session.txt"))
hand <- data.frame(id=LETTERS[1:6], time=c(1,2,3,3,4,4),
                   status=c(2,0,1,1,1,1), x=c(1,0,0,1,0,1))
hand$group <- as.character(hand$x)
set.seed(721012)
n <- 180L
worked <- data.frame(id=seq_len(n), time=sample(0:38,n,TRUE),
                     status=sample(0:3,n,TRUE,prob=c(.23,.41,.26,.1)),
                     x=rnorm(n), z=sample(-2:3,n,TRUE),
                     group=rep(c("North","East","West"),length.out=n))
cases <- list(hand=hand,worked=worked,untied=transform(worked,time=rank(time,ties.method="first")),
              nocensor=transform(worked,status=ifelse(status==0,2,status)),
              nocompetitor=transform(worked,status=ifelse(status>1,0,status)))
results <- list()
tests <- list()
for (label in names(cases)) {
  d <- cases[[label]]
  write.csv(d,file.path(out,paste0(label,"-input.csv")),row.names=FALSE)
  ci <- cuminc(d$time,d$status,group=d$group,cencode=0,rho=0)
  saveRDS(ci,file.path(out,paste0(label,"-cuminc.rds")))
  tests[[label]] <- data.frame(design=label,cause=rownames(ci$Tests),ci$Tests)
  x <- as.matrix(d[,intersect(c("x","z"),names(d)),drop=FALSE])
  for (grouped in c(FALSE,TRUE)) for (ordinal in c(FALSE,TRUE)) {
    g <- if(grouped) d$group else rep("all",nrow(d))
    ftime <- if(ordinal) match(d$time,sort(unique(d$time))) else d$time
    tag <- paste(label,grouped,ordinal,sep="-")
    results[[tag]] <- tryCatch(crr(ftime,d$status,x,cengroup=g,gtol=1e-13,maxiter=64,variance=TRUE),error=identity)
  }
}
write.csv(do.call(rbind,tests),file.path(out,"gray-tests.csv"),row.names=FALSE)
saveRDS(results,file.path(out,"crr-fresh.rds"))
detail <- lapply(names(results), function(tag) {
  fit <- results[[tag]]
  if(inherits(fit,"error")) return(data.frame(design=tag, converged=FALSE, detail=conditionMessage(fit)))
  data.frame(design=tag,converged=fit$converged,detail=paste(c(fit$coef,fit$score,fit$var),collapse=" "))
})
write.csv(do.call(rbind,detail),file.path(out,"crr-fresh.csv"),row.names=FALSE)
beta <- log(5/sqrt(63))
fit <- crr(hand$time,hand$status,as.matrix(hand$x),init=beta,maxiter=0,variance=TRUE)
se <- sqrt(fit$var[1,1])
levels <- c(.90,.95,.99)
margins <- qnorm((1+levels)/2)*se
write.csv(data.frame(level=levels,beta=beta,variance=fit$var[1,1],se=se,z=beta/se,p=2*pnorm(-abs(beta/se)),
           betaLower=beta-margins,betaUpper=beta+margins,shrLower=exp(beta-margins),shrUpper=exp(beta+margins)),
          file.path(out,"hand-wald.csv"),row.names=FALSE)
writeLines(capture.output(print(fit$converged)),file.path(out,"hand-matched-converged.txt"))
