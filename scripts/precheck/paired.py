"""Paired ratio (each run of the interleaved bench is one pair) with a bootstrap 95% interval: paired.py JSON... """
import json,sys,random,statistics as st
random.seed(1)
for f in sys.argv[1:]:
    for k,x in json.load(open(f)).items():
        if k.endswith('|layout'): continue
        a=x['old']; 
        for v in x:
            if v=='old': continue
            r=[q/p for p,q in zip(a,x[v])]; m=st.median(r)
            b=sorted(st.median(random.choices(r,k=len(r))) for _ in range(2000))
            print(f"{k:44}{v:7} n={len(r):2} min {min(x[v])/min(a)-1:+.1%} med {st.median(x[v])/st.median(a)-1:+.1%} paired {m-1:+.1%} [{b[50]-1:+.1%}, {b[1949]-1:+.1%}]")
