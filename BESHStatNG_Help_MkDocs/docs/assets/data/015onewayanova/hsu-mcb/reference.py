ï»¿"""Independent stdlib fixed GL linear-radius reference, with order refinement."""
from pathlib import Path
import math,json,csv,time,collections,importlib.util,sys
r=Path(sys.argv[1]).resolve() if len(sys.argv)>1 else Path(__file__).resolve().parents[1];config=json.loads((r/'verification/prespecified.json').read_text());start=time.time()
print(sys.version,flush=True);print({m:importlib.util.find_spec(m) is not None for m in ['numpy','scipy']},flush=True)
def gl(n):
 result=[]
 for i in range(1,n+1):
  x=math.cos(math.pi*(i-.25)/(n+.5))
  for _ in range(50):
   p0,p1=1.,x
   for j in range(2,n+1):p0,p1=p1,((2*j-1)*x*p1-(j-1)*p0)/j
   derivative=n*(x*p1-p0)/(x*x-1);step=p1/derivative;x-=step
   if abs(step)<2e-16:break
  result.append((x,2/((1-x*x)*derivative*derivative)))
 return result
rules={n:gl(n) for n in [16,24,32,48]}
def integral(f,a,b,n):
 mid=(a+b)/2;half=(b-a)/2
 return half*math.fsum(w*f(mid+half*x) for x,w in rules[n])
def normal_logcdf(x):
 if x>=0:return math.log1p(-.5*math.erfc(x/math.sqrt(2)))
 p=.5*math.erfc(-x/math.sqrt(2));return math.log(p) if p else -math.inf
def conditional(b,groups,n):
 breaks={0.,2.,4.,6.,8.,10.,12.}
 for lam,a,m in groups:
  for delta in [-8,-2,0,2,8]:
   z=(b+delta*a)/lam
   if 0<z<12:breaks.add(z)
 def f(z):
  log1=math.fsum(m*normal_logcdf((b-lam*z)/a) for lam,a,m in groups)
  log2=math.fsum(m*normal_logcdf((b+lam*z)/a) for lam,a,m in groups)
  return (-math.expm1(log1)-math.expm1(log2))*math.exp(-z*z/2)/math.sqrt(2*math.pi)
 points=sorted(breaks);return math.fsum(integral(f,a,b,n) for a,b in zip(points,points[1:]))
def beta_cf(a,b,x):
 qab=a+b;qap=a+1;qam=a-1;c=1.;d=1-qab*x/qap;d=1/d;h=d
 for m in range(1,1001):
  aa=m*(b-m)*x/((qam+2*m)*(a+2*m));d=1+aa*d;c=1+aa/c
  if abs(d)<1e-300:d=1e-300
  if abs(c)<1e-300:c=1e-300
  d=1/d;h*=d*c
  aa=-(a+m)*(qab+m)*x/((a+2*m)*(qap+2*m));d=1+aa*d;c=1+aa/c
  if abs(d)<1e-300:d=1e-300
  if abs(c)<1e-300:c=1e-300
  d=1/d;delta=d*c;h*=delta
  if abs(delta-1)<3e-15:return h
 raise RuntimeError('beta convergence')
def ttail(q,df):
 if q==0:return .5
 x=(df/q)/(q+df/q);a=df/2;b=.5
 bt=math.exp(math.lgamma(a+b)-math.lgamma(a)-math.lgamma(b)+a*math.log(x)+b*math.log1p(-x))
 value=bt*beta_cf(a,b,x)/a if x<(a+1)/(a+b+2) else 1-bt*beta_cf(b,a,1-x)/b
 return value/2
def tail(q,counts,nc,df,order=48):
 if len(counts)==1:return ttail(q,df)
 groups=[(math.sqrt(n/(n+nc)),math.sqrt(nc/(n+nc)),m) for n,m in collections.Counter(counts).items()]
 inner=32 if order==48 else 16
 if q==0:return conditional(0,groups,inner)
 logC=math.log(2)+df/2*math.log(df/2)-math.lgamma(df/2)
 if q>100 and df<=30:
  def f(b):return conditional(b,groups,inner)*math.exp(logC+(df-1)*math.log(b)-df*math.log(q)-df*b*b/(2*q*q))
  points=[0,1,2,4,6,8,12,20,40]
 else:
  scale=math.sqrt(2*df);lo=max(-scale,-14);points=[lo]+[float(x) for x in range(math.floor(lo)+1,15)]
  def f(x):
   radius=1+x/scale
   return conditional(q*radius,groups,inner)*math.exp(logC+(df-1)*math.log(radius)-df*radius*radius/2)/scale
 return math.fsum(integral(f,a,b,order) for a,b in zip(points,points[1:]))
def inverse(counts,nc,df,alpha,order):
 if alpha==.5 and len(counts)==1:return 0.
 lo=0.;hi=2.
 while tail(hi,counts,nc,df,order)>alpha:hi*=2
 for _ in range(42):
  mid=(lo+hi)/2
  if tail(mid,counts,nc,df,order)>alpha:lo=mid
  else:hi=mid
  if hi-lo<1e-8*max(1,hi):break
 return (lo+hi)/2
out=[]
for i,c in enumerate(config['probability_cases']):
 a=tail(c['q'],c['n'][1:],c['n'][0],c['df'],24);b=tail(c['q'],c['n'][1:],c['n'][0],c['df'],48)
 out.append(dict(id=i,tail=b,coarse=a,refinement=abs(a-b),seconds=time.time()-start));print('probability',out[-1],flush=True)
 (r/'verification/python-probabilities.json').write_text(json.dumps(out,indent=2))
crit=[]
for key,alpha in [('balanced',.05),('balanced',.01),('unequal',.05)]:
 raw=config['fixtures'][key];n=list(map(len,raw));df=sum(n)-len(n);cache={}
 for i,nc in enumerate(n):
  competitors=tuple(sorted(n[:i]+n[i+1:]));sig=(nc,competitors)
  if sig not in cache:
   a=inverse(competitors,nc,df,alpha,24);b=inverse(competitors,nc,df,alpha,48);cache[sig]=(a,b)
  a,b=cache[sig];crit.append(dict(fixture=key,alpha=alpha,id='g'+str(i),critical=b,coarse=a,refinement=abs(a-b),seconds=time.time()-start));print('critical',crit[-1],flush=True)
  (r/'verification/python-criticals.json').write_text(json.dumps(crit,indent=2))
print('completed seconds',time.time()-start,flush=True)
