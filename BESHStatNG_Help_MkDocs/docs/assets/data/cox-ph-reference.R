library(survival)
stopifnot(as.character(packageVersion("survival")) == "3.8.3")
print(sessionInfo())
options(digits=17, contrasts=c("contr.treatment","contr.poly"))
checks <- list(
  efron=coxph(Surv(time,status) ~ x1 + x2, read.csv("cox-ph-efron-data.csv"),
    ties="efron", init=c(0.1,-0.1), x=TRUE, y=TRUE, model=TRUE, na.action=na.omit,
    control=coxph.control(iter.max=50, eps=1e-10)),
  breslow=coxph(Surv(time,status) ~ x, read.csv("cox-ph-breslow-data.csv"),
    ties="breslow", init=0, x=TRUE, y=TRUE, model=TRUE, na.action=na.omit,
    control=coxph.control(iter.max=0, eps=1e-10)))
for (model in names(checks)) for (tr in c("identity","log","rank","km")) {
  for (term in c(FALSE,TRUE)) {
    z <- cox.zph(checks[[model]], transform=tr, terms=term, singledf=FALSE, global=TRUE)
    print(list(model=model, transform=tr, terms=term, table=z$table, time=z$time, transformed=z$x))
    if (model=="breslow") stopifnot(all(abs(z$table[,1]-4)<2e-13), all(z$table[,2]==1),
      all(abs(z$table[,3]-0.0455002638963584)<2e-13))
  }
}
