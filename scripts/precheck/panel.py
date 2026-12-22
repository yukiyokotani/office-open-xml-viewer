"""Side-by-side panel: panel.py OUT.png WIDTH_EACH [crop x0,y0,x1,y1 as fractions] -- img img img ..."""
import sys
from PIL import Image
a=sys.argv[1:]; i=a.index('--'); out,w=a[0],int(a[1]); crop=[float(x) for x in a[2].split(',')] if i>2 else None
ims=[]
for p in a[i+1:]:
    try: im=Image.open(p).convert('RGB')
    except FileNotFoundError: im=Image.new('RGB',(1190,1684),(255,200,200))
    if crop: im=im.crop((int(crop[0]*im.width),int(crop[1]*im.height),int(crop[2]*im.width),int(crop[3]*im.height)))
    ims.append(im.resize((w,round(im.height*w/im.width)),Image.LANCZOS))
W=sum(i.width+6 for i in ims);H=max(i.height for i in ims)
c=Image.new('RGB',(W,H),(255,0,0));x=0
for im in ims: c.paste(im,(x,0));x+=im.width+6
c.save(out)
