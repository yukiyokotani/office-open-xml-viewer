"""Score old and new renders of changed pages against the committed Office PDFs.
   judge.py OLD NEW CORPUS_ROOT FMT WORK
For each page: a blurred mean absolute grey difference (0-255) to the Windows and Mac PDF page, lower = closer."""
import sys, os, subprocess, glob
import numpy as np
from PIL import Image, ImageFilter
old,new,root,fmt,work=sys.argv[1:6]
def load(p,size=None):
    if not p or not os.path.exists(p): return None
    im=Image.open(p).convert('L')
    if size and im.size!=size: im=im.resize(size)
    return im
def dist(a,b): 
    if a is None or b is None: return None
    f=ImageFilter.GaussianBlur(3)
    return float(np.abs(np.asarray(a.filter(f)).astype(float)-np.asarray(b.filter(f)).astype(float)).mean())
def pngs(d): return sorted(glob.glob(d+'/*.png'),key=lambda p:int(os.path.basename(p)[:-4]))
stems=sorted(set(os.listdir(f'{old}/{fmt}'))|set(os.listdir(f'{new}/{fmt}')))
F=lambda v:'   -  ' if v is None else f'{v:6.2f}'
for s in stems:
    O,N=pngs(f'{old}/{fmt}/{s}'),pngs(f'{new}/{fmt}/{s}')
    P={}
    for v in ('win','mac'):
        pdf=f'{root}/packages/{fmt}/public/corpus/{s}.{v}.pdf'
        d=f'{work}/{s}.{v}'
        if os.path.exists(pdf):
            if not os.path.isdir(d):
                os.makedirs(d); w=Image.open((N or O)[0]).size[0]
                subprocess.run(['pdftoppm','-png','-scale-to-x',str(w),'-scale-to-y','-1',pdf,d+'/p'],check=True)
                for q in glob.glob(d+'/p-*.png'): os.rename(q,f"{d}/{int(q.rsplit('-',1)[1][:-4])}.png")
            P[v]=pngs(d)
    print(f"{s}: pages old {len(O)} new {len(N)} win {len(P['win']) if 'win' in P else '-'} mac {len(P['mac']) if 'mac' in P else '-'}")
    for i in range(max(len(O),len(N))):
        o,n=(load(x[i]) if i<len(x) else None for x in (O,N))
        if o and n and o.size==n.size and np.array_equal(np.asarray(o),np.asarray(n)): continue
        r=[]
        for v in ('win','mac'):
            q=load(P[v][i],(n or o).size) if v in P and i<len(P[v]) else None
            r.append(f'{v} old {F(dist(o,q))} new {F(dist(n,q))}')
        print(f'   p{i+1}  '+'  '.join(r))
