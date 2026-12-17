"""Generate the Filip test references from the committed binary64 inputs."""
from decimal import Decimal as D, localcontext
from pathlib import Path
import csv, json, math, sys, struct

def transpose(rows): return list(zip(*rows))
def dot(x,y): return sum((a*b for a,b in zip(x,y)),D(0))
def invert(x):
    p=len(x)
    a=[list(row)+[D(i==j) for j in range(p)] for i,row in enumerate(x)]
    for i in range(p):
        pivot=max(range(i,p),key=lambda j:abs(a[j][i]))
        a[i],a[pivot]=a[pivot],a[i]
        div=a[i][i]
        a[i]=[value/div for value in a[i]]
        for j in range(p):
            if i==j: continue
            scale=a[j][i]
            a[j]=[old-scale*new for old,new in zip(a[j],a[i])]
    return [row[p:] for row in a]

def fit(X,y,intercept,weights=None):
    weights=weights or [D(1)]*len(y)
    wx=[[w*t for t in row] for row,w in zip(X,weights)]
    cols=transpose(X); weighted_cols=transpose(wx)
    covariance_base=invert([[dot(a,b) for b in weighted_cols] for a in cols])
    cross=[dot(c,y) for c in weighted_cols]
    beta=[dot(row,cross) for row in covariance_base]
    fitted=[dot(row,beta) for row in X]
    residual=[a-b for a,b in zip(y,fitted)]
    sse=dot(residual,[w*e for w,e in zip(weights,residual)])
    df=len(y)-len(cols)
    mse=sse/df
    cov=[[value*mse for value in row] for row in covariance_base]
    se=[row[i].sqrt() for i,row in enumerate(cov)]
    hat=[w*dot([dot(inv,row) for inv in covariance_base],row) for w,row in zip(weights,X)]
    mean=dot(y,weights)/sum(weights) if intercept else D(0)
    total=dot(weights,[(v-mean)**2 for v in y])
    return dict(beta=beta,se=se,covariance=cov,fitted=fitted,residual=residual,hat=hat,sse=sse,df=df,
                residual_sd=mse.sqrt(),total=total,regression_ss=total-sse,R2=1-sse/total,
                F=(total-sse)/(len(cols)-int(intercept))/mse if sse else None)

def checked(matrix, response, intercept=True,weights=None):
    high=None
    for precision in (80,120):
        with localcontext() as ctx:
            ctx.prec=precision
            design=matrix() if callable(matrix) else matrix
            result=fit(design,response,intercept,weights)
        if high is not None:
            for k in ('beta','se','hat','fitted','residual'):
                assert max(abs(a-b) for a,b in zip(high[k],result[k])) < D('1e-49'),k
        high=result
    return high

def poly(x): return [[v**i if i else D(1) for i in range(11)] for v in x]
def exactly(value): return D.from_float(value)
def bits(value): return struct.pack('>d',value).hex().upper()
def unbits(value): return struct.unpack('>d',bytes.fromhex(value))[0]

# Compute a direct F tail using the incomplete beta expansion at small x.
# Integral I_x(a,b) = x^a/B(a,b) * sum_k (1-b)_k*x^k/(k!*(a+k)).
# The witnesses use integral or half-integral parameters and x <= 1/2.
PI=D('3.141592653589793238462643383279502884197169399375105820974944592307816406286208998628034825342117067982148086513282306647')
def gamma(t):
    result=D(1)
    while t>D(1):
        t-=1; result*=t
    return result if t==1 else result*PI.sqrt()

def direct_tail(f, a_df, b_df):
    a,b=D(b_df)/2,D(a_df)/2
    x=D(b_df)/(D(b_df)+f*a_df)
    if f==0: return D(1)
    assert x<D(1)
    total=1/a; product=D(1)
    for k in range(1,2000):
        product*=((D(k)-b)*x/k)
        term=product/(a+k);total+=term
        if abs(term)<D('1e-108'): break
    return x**a*total*gamma(a+b)/(gamma(a)*gamma(b))

GENERATOR_VERSION = '1'


def reference_record(fit_result):
    fit = fit_result
    mse = fit['sse']/fit['df']
    yield ['beta', *fit['beta']]
    yield ['se', *fit['se']]
    yield ['fit', fit['R2'], fit['residual_sd']]
    yield ['model', fit['regression_ss'], 10, fit['regression_ss']/10, fit['F'], direct_tail(fit['F'], 10, fit['df'])]
    yield ['error', fit['sse'], fit['df'], mse]
    yield ['total', fit['total'], fit['df']+10]
    for i, row in enumerate(fit['covariance']):
        yield [f'cov{i}', *row]
    for i, (predicted, e, h) in enumerate(zip(fit['fitted'], fit['residual'], fit['hat'])):
        standardized = e/(mse*(1-h)).sqrt()
        cooks = standardized**2*h/(11*(1-h))
        yield [f'diag{i}', predicted, e, h, standardized, cooks, e/(1-h)]


def generate(root, kind):
    import hashlib
    text = (root/f'filip_{kind}_bits.csv').read_text(encoding='ascii')
    lines = text.splitlines()
    headers = lines[0].split(',')
    expected_headers = ['Y', 'X'] if kind == 'authored' else ['Y','Intercept',*[f'X{i}' for i in range(1,11)]]
    assert headers == expected_headers
    integers = [row.split(',') for row in lines[1:]]
    assert len(integers)==82 and all(len(row)==len(headers) for row in integers)
    observed = [list(map(lambda v: exactly(unbits(v)), row)) for row in integers]
    assert kind == 'authored' or all(row[1] == 1 for row in observed)
    result=[]
    for precision in (80, 120):
        with localcontext() as ctx:
            ctx.prec=precision
            design=poly([row[1] for row in observed]) if kind == 'authored' else [row[1:] for row in observed]
            result.append(list(reference_record(fit(design,[row[0] for row in observed],True))))
    for before, after in zip(*result):
        assert before[0]==after[0]
        for a,b in zip(before[1:],after[1:]):
            assert abs(a-b) <= D('1e-49')*max(D(1),abs(b)), (after[0],a,b)
    digest = hashlib.sha256(('\n'.join(lines)+'\n').encode('ascii')).hexdigest()
    table = [['sha256',digest],['generator',GENERATOR_VERSION,80,120],*result[1]]
    return '\n'.join(','.join(str(value) if not isinstance(value, D) else format(value, '.24g') for value in row) for row in table)+'\n'


if __name__ == '__main__':
    root = Path(__file__).resolve().parent
    assert sys.argv[1:] in ([], ['--check'])
    for kind in ('authored','supplied'):
        path=root/f'filip_{kind}_fit.csv'
        expected=generate(root,kind)
        if sys.argv[1:]:
            assert path.read_text(encoding='ascii')==expected, path
        else:
            path.write_text(expected,encoding='ascii',newline='\n')