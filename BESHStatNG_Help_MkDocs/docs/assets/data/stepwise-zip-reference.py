import numpy as np
from scipy.optimize import brentq, root
from scipy.special import expit, gammaln
import scipy, sys

def profile8(interior):
    fractions = np.array([.4 if interior else .1,.8])
    positive = 10*(1-fractions)
    target = 17 if interior else 13
    mu = brentq(lambda m: np.sum(np.where(fractions>np.exp(-m),positive/(-np.expm1(-m)),10)*m)-target,.1,10)
    pi = np.maximum(0,(fractions-np.exp(-mu))/(-np.expm1(-mu)))
    print('Grouped inflation profile',interior, 'mu',mu,'pi',pi,'predicted',(1-pi)*mu,'minus probability derivative',np.exp(mu)-10 if not interior else None)
def joint(y,x,z,beta):
    p=x.shape[1]; mu=np.exp(x@beta[:p]); pi=expit(z@beta[p:])
    p0=pi+(1-pi)*np.exp(-mu); ppos=(1-pi)*(-np.expm1(-mu))
    zero=y==0
    q=np.where(zero,(1-pi)*np.exp(-mu)/p0,1)
    ll=np.sum(np.where(zero,np.log(p0),np.log1p(-pi)-mu+y*np.log(mu)-gammaln(y+1)))
    uc=q*(y-mu)
    uz=np.where(zero,pi*ppos/p0,-pi)
    score=np.r_[x.T@uc,z.T@uz]
    scale=np.r_[np.abs(x).T@abs(uc),np.abs(z).T@abs(uz)]
    m0=np.where(zero,q*(1-q),0)
    count=x.T@((q*mu-m0*mu**2)[:,None]*x)
    cross=x.T@((-mu*m0)[:,None]*z)
    infl=z.T@((pi*(1-pi)-m0)[:,None]*z)
    H=np.block([[count,cross],[cross.T,infl]])
    project=[]
    for design,residual in [
        (x*(np.sqrt(q*mu))[:,None],np.sqrt(q)*(y-mu)/np.sqrt(mu)),
        (z*(pi*np.sqrt(ppos/p0))[:,None],np.where(zero,ppos,-p0)/np.sqrt(p0*ppos))]:
        Q=np.linalg.svd(design,full_matrices=False)[0]
        project.append(np.linalg.norm(Q.T@residual))
    return dict(ll=ll,score=score,scale=scale,eigen=np.linalg.eigvalsh(H),project=project,pi=pi[[0,-1]],mu=mu[[0,-1]])
if __name__=='__main__':
    print(sys.version,'SciPy',scipy.__version__)
    profile8(False)
    profile8(True)
    y=np.r_[0,np.ones(9),np.zeros(8),2,2]
    pi=np.array([1.11248e-8,.680918101])
    logits=np.log(pi)-np.log1p(-pi)
    for za in (np.r_[np.full(10,-1),np.ones(10)],np.r_[np.ones(10),np.zeros(10)]):
        z=np.c_[np.ones(20),za]
        b=np.r_[np.log(.985533946),np.linalg.lstsq(z,np.repeat(logits,10),rcond=None)[0]]
        print('Probability score control',joint(y,np.ones((20,1)),z,b))
    y=np.r_[np.zeros(12),np.full(4,2),np.full(4,4),np.full(6,9)]
    for x in (np.ones((26,1)),np.c_[np.ones(26),np.r_[np.zeros(20),np.ones(6)]]):
        z=np.ones((26,1))
        start=[1.6,-.1] if x.shape[1]==1 else [1,1.2,-.3]
        b=root(lambda b: joint(y,x,z,b)['score'],start,tol=1e-11).x
        j=joint(y,x,z,b)
        assert np.linalg.norm(j['score'])<1e-8
        print('Count-term comparison', b, 'AIC', -2*j['ll']+2*len(b),j)
