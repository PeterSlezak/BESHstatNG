"""Independent fixed-order Gauss-Legendre radius/normal quadrature; stdlib only.
No production formulas for statistics or production integration implementation imported.
Orders 24 and 48 are compared; this is numerical convergence evidence, not an interval proof.
"""
import csv, json, math, pathlib, sys, time
import argparse
parser=argparse.ArgumentParser()
parser.add_argument('--output-directory',required=True,type=pathlib.Path)
args=parser.parse_args()
root=args.output_directory.resolve()
root.mkdir(parents=True,exist_ok=True)
cases = json.loads((pathlib.Path(__file__).resolve().parent/'dunnett-prespecified.json').read_text())
def legendre(n):
    out=[]
    for k in range(1,n+1):
        z=math.cos(math.pi*(k-.25)/(n+.5))
        for _ in range(100):
            p0,p1=1.,z
            for j in range(2,n+1): p0,p1=p1,((2*j-1)*z*p1-(j-1)*p0)/j
            derivative=n*(z*p1-p0)/(z*z-1)
            step=p1/derivative; z-=step
            if abs(step)<3e-16: break
        out.append((z,2/((1-z*z)*derivative**2)))
    return out
def quadrature(f, breaks, nodes):
    terms=[]
    for lo,hi in zip(breaks,breaks[1:]):
        mid=(lo+hi)/2; half=(hi-lo)/2
        terms.append(half*math.fsum(w*f(mid+half*x) for x,w in nodes))
    return math.fsum(terms)
def tail(q, counts, nc, df, order):
    nodes=legendre(order)
    lam=[math.sqrt(n/(n+nc)) for n in counts]; a=[math.sqrt(nc/(n+nc)) for n in counts]
    rmax=min(24/q, max(2,1+24/math.sqrt(2*df)))
    breaks=sorted({0.,rmax,*[min(rmax,max(0,1+k/math.sqrt(2*df))) for k in range(-16,17,2)],*[min(rmax,r) for r in (.0625,.125,.25,.5,.75,1,1.25,1.5,2,3,6,12)]})
    normal=lambda v: .5*math.erfc(-v/math.sqrt(2))
    constant=math.log(2)+df/2*math.log(df/2)-math.lgamma(df/2)
    def fr(r):
        b=q*r
        def fz(z):
            # Direct union via log1p/expm1, distinct from production recurrence.
            out=[normal((-b-l*z)/aa)+normal((l*z-b)/aa) for l,aa in zip(lam,a)]
            prob=1. if max(out)>=1 else -math.expm1(math.fsum(math.log1p(-v) for v in out))
            return prob*math.sqrt(2/math.pi)*math.exp(-z*z/2)
        zbreaks=sorted({0.,2.,4.,6.,8.,10.,12.,*[min(12.,max(0.,(b+d*aa)/l)) for l,aa in zip(lam,a) for d in (-8,0,8)]})
        return quadrature(fz,zbreaks,nodes)*math.exp(constant+(df-1)*math.log(r)-df*r*r/2)
    return quadrature(fr,breaks,nodes)
started=time.perf_counter()
records=[]
for i,case in enumerate(cases['probability_cases']):
    counts=case.get('counts',[case.get('n',10)]*(case.get('m',1)+1))
    nc=counts[0]; counts=counts[1:]
    vals=[tail(case['q'],counts,nc,case['df'],order) for order in (24,48)]
    rec=dict(case=i,counts=counts,control_count=nc,df=case['df'],q=case['q'],coarse=vals[0],value=vals[1],refinement=abs(vals[1]-vals[0]))
    records.append(rec); print(json.dumps(rec),flush=True)
(root/'python-probabilities.json').write_text(json.dumps(dict(seconds=time.perf_counter()-started,version=sys.version,cases=records),indent=2))
raw=cases['raw']; means={k:math.fsum(v)/len(v) for k,v in raw.items()}
df=sum(len(v)-1 for v in raw.values()); sse=math.fsum((y-means[k])**2 for k,v in raw.items() for y in v); mse=sse/df
worked=[]
for k in ('A','B','D'):
    se=math.sqrt(mse*(1/len(raw[k])+1/len(raw['C']))); d=means[k]-means['C']
    p=tail(abs(d/se),[4,6,7],5,df,48)
    worked.append(dict(id=k,estimate=d,se=se,p=p,df=df,mse=mse))
(root/'python-worked.json').write_text(json.dumps(worked,indent=2))
