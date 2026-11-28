args<-commandArgs(trailingOnly=TRUE);root<-normalizePath(args[1],winslash="/");options(digits=17)
cases<-data.frame(id=0:6,n1=c(1,2,500001,3,3,1,2),n2=c(2,2,500001,3,3,2,2),alpha=c(1e-6,.001,1e-6,.05,.01,.1,.5),domain=c(0,1,6,-1,-1,-1,-1))
cases$df<-cases$n1+cases$n2-2
# Direct upper-tail qt avoids loss from forming 1-alpha at small alpha.
cases$critical<-mapply(function(a,df)qt(a,df,lower.tail=FALSE),cases$alpha,cases$df)
cases$tail<-mapply(function(q,df)pt(q,df,lower.tail=FALSE),cases$critical,cases$df)
write.csv(cases,file.path(root,"verification/student-reference.csv"),row.names=FALSE)
write.table(cases,file.path(root,"verification/student-reference.tsv"),sep="\t",quote=FALSE,row.names=FALSE)
cat(R.version.string,"; direct upper-tail qt/pt; fixed cases\n");print(cases)
