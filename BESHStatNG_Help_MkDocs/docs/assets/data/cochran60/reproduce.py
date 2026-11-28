import csv,sys,json
from fractions import Fraction as F
with open(sys.argv[1] if len(sys.argv)>1 else 'gear-wide.csv',newline='') as f: rows=list(csv.DictReader(f))
groups={key:[F(row[key]) for row in rows] for key in rows[0]}
def variance(xs):
    mean=sum(xs)/len(xs);return sum((x-mean)**2 for x in xs)/(len(xs)-1)
v={key:variance(xs) for key,xs in groups.items()};total=sum(v.values());C=max(v.values())/total
print(json.dumps({'variances':{k:{'exact':str(x),'decimal':float(x)} for k,x in v.items()},'sum':float(total),'overall':float(variance(sum(groups.values(),[]))),'C':float(C)},indent=2))
# Base R supplies independent beta/F precision. No NumPy/SciPy installation needed.
