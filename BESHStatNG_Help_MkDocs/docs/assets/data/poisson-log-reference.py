import json,sys,platform
from pathlib import Path
import numpy as np
import scipy
from scipy.special import gammaln,xlogy
from scipy.stats import norm,chi2

def reference(x,y,offset=None,weights=None,intercept=True):
    y=np.asarray(y,dtype=float); x=np.asarray(x,dtype=float).reshape(len(y),-1)
    w=np.ones(len(y)) if weights is None else np.asarray(weights,dtype=float)
    off=np.zeros(len(y)) if offset is None else np.asarray(offset,dtype=float)
    X=np.column_stack((np.ones(len(y)),x)) if intercept else x
    b=np.zeros(X.shape[1]);
    for _ in range(80):
        mu=np.exp(X@b+off); I=X.T@((w*mu)[:,None]*X); score=X.T@(w*(y-mu)); step=np.linalg.solve(I,score)
        while np.max(np.abs(X@step))>1: step*=.5
        b+=step
        if np.max(np.abs(step))<1e-14: break
    else: raise ValueError('independent fit did not converge')
    eta=X@b+off; mu=np.exp(eta); I=X.T@((w*mu)[:,None]*X); cov=np.linalg.inv(I); se=np.sqrt(np.diag(cov)); z=b/se
    null=np.exp(off)*(np.dot(w,y)/np.dot(w,np.exp(off)) if intercept else 1)
    def rd(m):
        d=(y-m)/m; near=abs(d)<1e-4; result=np.empty_like(m)
        result[near]=2*m[near]*d[near]**2*(.5-d[near]/6+d[near]**2/12-d[near]**3/20+d[near]**4/30)
        result[~near]=2*(xlogy(y[~near],y[~near]/m[~near])-(y[~near]-m[~near]))
        return result
    dev=rd(mu); ll=xlogy(y,mu)-mu-gammaln(y+1); df=len(y)-len(b); lr=sum(rd(null))-sum(dev)
    hat=(w*mu)*np.einsum('ij,jk,ik->i',X,cov,X); pearson=(y-mu)/np.sqrt(mu)
    return dict(design=X.tolist(), y=y.tolist(), offset=off.tolist(), weights=w.tolist(), beta=b.tolist(), eta=eta.tolist(), means=mu.tolist(), covariance=cov.tolist(),se=se.tolist(), score=(X.T@(w*(y-mu))).tolist(), information=I.tolist(), df=df,
        ci=np.column_stack((b-norm.ppf(.975)*se,b+norm.ppf(.975)*se)).tolist(), p=(2*norm.sf(abs(z))).tolist(),
        deviance=float(sum(dev)), nullDeviance=float(sum(rd(null))),goFP=chi2.sf(sum(dev),df), lr=lr, lrP=chi2.sf(lr,len(b)-intercept) if len(b)>int(intercept) and lr>=0 else None,
        pearson=float(sum(pearson**2)), ll=float(sum(ll)), independentWeightedLogMassContrast=float(np.dot(w,ll)), aic=float(2*len(b)-2*sum(ll)), hats=hat.tolist(),
        raw=(y-mu).tolist(), devianceResidual=(np.sign(y-mu)*np.sqrt(dev)).tolist(), pearsonResidual=pearson.tolist())

def cases():
    y=[0,1,2,1,2,3]; x=[0,0,0,1,1,1]
    y2=[1,4,3,7,5,4,11,8]; x2=[0,1,2,3,4,5,6,7]; off=np.log([1,2,1,4,2,1,3,2]); w=[1,2,3,4,2,1,1,3]
    fit={'hand':reference(x,y),'offsetIntercept':reference([[]]*4,[1,4,3,7],np.log([1,2,1,4])),
          'offsetWeightedIntercept':reference([[]]*4,[1,4,3,7],np.log([1,2,1,4]),[1,2,3,4]),
          'combined':reference(x2,y2,off,w),'offset':reference(x2,y2,off),'weights':reference(x2,y2,None,w),
          'shifted':reference(x2,y2,off+.75,w),'noIntercept':reference(np.array(x2)+1,y2,off,None,False),
          'factor':reference([[0,0,0],[0,0,0],[0,1,0],[0,1,0],[0,1,0],[1,0,0],[1,0,0],[1,1,1],[1,1,1]], [1,2,2,3,1,4,2,6,3]),
          'tiny':reference([0,0,0,1,1,1],[0,1,2,90,100,110])}
    assert 0 < fit['tiny']['lrP'] < 6e-86
    assert abs(fit['tiny']['lrP'] / 5.0652394370094e-86 - 1) < 1e-10
    fit['unitLeverage'] = reference([0,0,0,0,1],[1,2,4,0,3])
    assert abs(fit['unitLeverage']['hats'][-1] - 1) < 1e-14
    assert np.allclose(fit['hand']['covariance'],[[1/3,-1/3],[-1/3,1/2]])
    assert abs(np.exp(fit['offsetWeightedIntercept']['beta'][0])-46/24)<1e-14
    return {'numpy':np.__version__,'scipy':scipy.__version__,'python':platform.python_version(),'relative':3e-6,'tailRelative':2e-6,'models':fit}
if __name__=='__main__': print(json.dumps(cases(),indent=2,allow_nan=False))
