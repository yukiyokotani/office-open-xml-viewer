"""List changed pages between two render trees: diff.py OLD NEW FMT"""
import sys,json,numpy as np
from PIL import Image
o,n,fmt=sys.argv[1:4]
A,B=(json.load(open(d+'/index.json')) for d in (o,n))
same=tot=0
for k in sorted(B):
    if not k.startswith(fmt): continue
    a,b=A[k],B[k]
    tot+=len(b) if isinstance(b,list) else 1
    if a==b: same+=len(b); continue
    if isinstance(a,str) or isinstance(b,str): print(k,'OLD',str(a)[:60],'NEW',str(b)[:60]); continue
    r=[]
    for i in range(max(len(a),len(b))):
        if i>=min(len(a),len(b)): r.append(f'{i+1}:only'); continue
        if a[i]==b[i]: same+=1; continue
        x,y=(np.asarray(Image.open(f'{d}/{k}/{i+1}.png').convert('RGB')).astype(int) for d in (o,n))
        r.append(f'{i+1}:{(abs(x-y).max(2)>30).mean()*100:.3f}%' if x.shape==y.shape else f'{i+1}:size')
    print(k,f'{len(a)}->{len(b)}',' '.join(r))
print(fmt,'pages',tot,'identical',same)
