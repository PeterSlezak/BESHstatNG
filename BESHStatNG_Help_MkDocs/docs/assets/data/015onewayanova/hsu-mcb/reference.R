args <- commandArgs(trailingOnly=TRUE); root <- normalizePath(args[1],winslash="/")
options(digits=17,warn=1)
cat(R.version.string,"\n")
for(p in c("mvtnorm","multcomp","MCB")) cat(p,if(requireNamespace(p,quietly=TRUE)) as.character(packageVersion(p)) else "NOT_AVAILABLE","\n")
cache<-new.env(parent=emptyenv()); maxInner<-0; calls<-0
normalTail<-function(b,counts,nc){
 v<-1/counts;vb<-1/nc
 f<-function(z) vapply(z,function(z0) -expm1(sum(pnorm((b*sqrt(v+vb)+sqrt(vb)*z0)/sqrt(v),log.p=TRUE)))*dnorm(z0),0.)
 result<-integrate(f,-12,12,rel.tol=2e-10,abs.tol=1e-27,subdivisions=1500,stop.on.error=FALSE)
 if(result$message!="OK") stop(paste("inner",result$message))
 maxInner<<-max(maxInner,result$abs.error);result$value
}
tailProb<-function(q,counts,nc,df){
 calls<<-calls+1
 if(length(counts)==1) return(list(value=pt(q,df,lower.tail=FALSE),error=0))
 if(q==0) return(list(value=normalTail(0,counts,nc),error=maxInner+4e-33))
 # Distinct from production log-radius: adaptive LINEAR radius, standardized for
 # concentrated high df. For huge q/low df integrate b=q*r to retain tiny tails.
 logC<-log(2)+df/2*log(df/2)-lgamma(df/2)
 if(q>100 && df<=30){
  f<-function(b) vapply(b,function(x){if(x==0)return(0); normalTail(x,counts,nc)*exp(logC+(df-1)*log(x)-df*log(q)-df*x*x/(2*q*q))},0.)
  result<-integrate(f,0,40,rel.tol=2e-9,abs.tol=1e-28,subdivisions=1500,stop.on.error=FALSE)
  omitted<-0 # numerator beyond 40 has negligible normal tails; checked marginal bounds below.
 }else{
  scale<-sqrt(2*df);lo<-max(-scale,-14);hi<-14
  f<-function(x) vapply(x,function(t){radius<-1+t/scale;if(radius<=0)return(0);normalTail(q*radius,counts,nc)*exp(logC+(df-1)*log(radius)-df*radius*radius/2)/scale},0.)
  result<-integrate(f,lo,hi,rel.tol=2e-9,abs.tol=1e-27,subdivisions=1500,stop.on.error=FALSE)
  omitted<-pchisq(df*(1+lo/scale)^2,df)+pchisq(df*(1+hi/scale)^2,df,lower.tail=FALSE)
 }
 if(result$message!="OK")stop(paste("outer",result$message))
 p<-result$value;marg<-pt(q,df,lower.tail=FALSE)
 if(p+max(result$abs.error,1e-12*marg)<marg || p-result$abs.error>min(1,length(counts)*marg)+1e-12*marg)stop("marginal/union bound")
 list(value=p,error=result$abs.error+omitted+4e-33)
}
critical<-function(n,b,df,alpha){
 key<-paste(n[b],paste(sort(n[-b]),collapse=","),df,alpha,sep=":")
 if(exists(key,envir=cache,inherits=FALSE))return(get(key,envir=cache))
 if(length(n)==2){value<-qt(1-alpha,df);answer<-list(value=value,error=0)}else{
  lo<-qt(1-alpha,df);hi<-qt(1-alpha/(length(n)-1),df)
  f<-function(q)tailProb(q,n[-b],n[b],df)$value-alpha
  while(f(hi)>0)hi<-hi*1.2+.1
  result<-uniroot(f,c(lo,hi),tol=1e-9*max(1,hi),maxiter=100)
  answer<-list(value=result$root,error=result$estim.prec)
 }
 assign(key,answer,envir=cache);answer
}
prob<-read.csv(file.path(root,"verification/probability-inputs.csv"),stringsAsFactors=FALSE)
rows<-list();started<-proc.time()[3]
for(i in seq_len(nrow(prob))){
 n<-as.integer(strsplit(prob$counts[i],";",fixed=TRUE)[[1]]);maxInner<-0;p<-tailProb(prob$q[i],n[-1],n[1],prob$df[i])
 rows[[i]]<-data.frame(id=prob$id[i],q=prob$q[i],df=prob$df[i],tail=p$value,outer_error=p$error,max_inner_error=maxInner,marginal=pt(prob$q[i],prob$df[i],lower.tail=FALSE),seconds=proc.time()[3]-started)
 write.csv(do.call(rbind,rows),file.path(root,"verification/r-probabilities.csv"),row.names=FALSE)
 cat("probability",prob$id[i],p$value,"error",p$error,"\n")
}
raw<-read.csv(file.path(root,"verification/raw-inputs.csv"));out<-list();cals<-list()
for(key in unique(raw$fixture)){
 d<-raw[raw$fixture==key,];d$group<-factor(d$group,levels=unique(d$group));fit<-lm(value~group,data=d)
 values<-split(d$value,d$group);n<-sapply(values,length);means<-sapply(values,mean);df<-df.residual(fit);sse<-sum(residuals(fit)^2);mse<-sse/df
 for(alpha in c(.05,.01)){
  cs<-sapply(seq_along(n),function(b) critical(n,b,df,alpha)$value)
  for(b in seq_along(n))cals[[length(cals)+1]]<-data.frame(fixture=key,alpha=alpha,id=names(n)[b],n=n[b],mean=means[b],df=df,sse=sse,mse=mse,critical=cs[b])
  for(direction in c(1,-1)){
   y<-direction*means;h<-matrix(NA,length(n),length(n))
   for(b in seq_along(n))for(j in seq_along(n))if(j!=b)h[b,j]<-y[b]-y[j]+cs[b]*sqrt(mse*(1/n[b]+1/n[j]))
   m<-apply(h,1,min,na.rm=TRUE);B<-which(m>=0)
   for(i in seq_along(n)){
    references<-which(seq_along(n)!=i & y==max(y[-i]));e<-means[i]-means[references[1]]
    L<-min(c(0,-h[setdiff(B,i),i]));U<-if(i%in%B)m[i] else 0
    lower<-if(direction==1)L else -U;upper<-if(direction==1)U else -L
    drivers<-if(L==0)B else setdiff(B,i)[-h[setdiff(B,i),i]==L]; upperDrivers<-if(U==0)B else i
    out[[length(out)+1]]<-data.frame(fixture=key,alpha=alpha,direction=direction,id=names(n)[i],estimate=e,lower=lower,upper=upper,retained=i%in%B,margin=m[i],reference_ids=paste(names(n)[references],collapse=";"),oriented_lower_drivers=paste(names(n)[drivers],collapse=";"),margin_drivers=paste(names(n)[which(h[i,]==m[i])],collapse=";"),lower_candidates=paste(names(n)[if(direction==1)drivers else upperDrivers],collapse=";"),upper_candidates=paste(names(n)[if(direction==1)upperDrivers else drivers],collapse=";"))
   }
  }
  write.csv(do.call(rbind,cals),file.path(root,"verification/r-calibrations.csv"),row.names=FALSE)
  write.csv(do.call(rbind,out),file.path(root,"verification/r-rows.csv"),row.names=FALSE)
  cat("fixture",key,"alpha",alpha,"criticals",cs,"\n")
 }
}
cat("completed seconds",proc.time()[3]-started,"tail calls",calls,"\n")
