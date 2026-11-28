args<-commandArgs(trailingOnly=TRUE); options(digits=17)
g<-read.csv(if(length(args)) args[1] else "gear-wide.csv",check.names=FALSE)
v<-sapply(g,var); k<-ncol(g); n<-nrow(g); a<-(n-1)/2; b<-(k-1)*a
C<-max(v)/sum(v); print(v); cat("Sum",sum(v),"SSE",sum(v)*(n-1),"Overall",var(unlist(g)),"C",C,"p_bound",min(1,k*pbeta(C,a,b,lower.tail=FALSE)),"\n")
for(alpha in c(.05,.01)) {critical<-qbeta(alpha/k,a,b,lower.tail=FALSE); cat("alpha",alpha,"critical",critical,"critical variance",critical*sum(v),"reject",C>critical,"\n")}
