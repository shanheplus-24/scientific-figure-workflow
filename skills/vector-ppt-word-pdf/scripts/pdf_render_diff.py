"""Compare every rendered RGB pixel, page dimensions, rotation and page count.
Usage: pdf_render_diff.py a.pdf b.pdf [dpi=150] [area-share-for-reporting=0.0005]
Area and channel thresholds classify differences in the report; they never hide them
or turn a changed page into a successful exit. Equality is only at the selected DPI.
"""
import argparse
import os
from concurrent.futures import ProcessPoolExecutor
import numpy as np
import pymupdf


def page_diff(job):
    a,b,i,dpi=job
    with pymupdf.open(a) as da, pymupdf.open(b) as db:
        p,q=da[i],db[i]
        if p.rect!=q.rect or p.mediabox!=q.mediabox or p.cropbox!=q.cropbox or p.rotation!=q.rotation:
            return i+1,'different page boxes or rotation',None,None
        x,y=(t.get_pixmap(dpi=dpi,colorspace=pymupdf.csRGB,alpha=False) for t in (p,q))
        if (x.width,x.height)!=(y.width,y.height): return i+1,'different raster sizes',None,None
        X=np.frombuffer(x.samples_mv,np.uint8).reshape(x.h,x.w,3); Y=np.frombuffer(y.samples_mv,np.uint8).reshape(y.h,y.w,3)
        n=strong=0; total=0; box=None
        for start in range(0,len(X),128):
            d=np.abs(np.subtract(X[start:start+128],Y[start:start+128],dtype=np.int16)).max(axis=2)
            ys,xs=np.nonzero(d); n+=len(xs); strong+=int(np.count_nonzero(d>40)); total+=int(d.sum())
            if len(xs):
                r=(int(xs.min()),int(ys.min()+start),int(xs.max()+1),int(ys.max()+1+start))
                box=r if box is None else (min(r[0],box[0]),min(r[1],box[1]),max(r[2],box[2]),max(r[3],box[3]))
        pixels=x.width*x.height
        return i+1, n, (strong/pixels,total/pixels), tuple(round(k*72/dpi,3) for k in box) if box else None


def main():
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('a'); ap.add_argument('b'); ap.add_argument('dpi',type=int,nargs='?',default=150); ap.add_argument('threshold',type=float,nargs='?',default=.0005)
    a=ap.parse_args()
    if a.dpi<=0 or not 0<=a.threshold<=1: ap.error('invalid DPI/area share')
    with pymupdf.open(a.a) as da,pymupdf.open(a.b) as db:
        na,nb=len(da),len(db); n=min(na,nb); largest=max((p.rect.width*p.rect.height*(a.dpi/72)**2 for p in da),default=0)
    bad=abs(na-nb)
    if bad: print('page count differs:',na,nb)
    jobs=[(a.a,a.b,i,a.dpi) for i in range(n)]
    try:
        import psutil
        mem=psutil.virtual_memory().available*.65
    except ImportError: mem=512*1024**2
    workers=max(1,min(n,32,os.cpu_count() or 1,int(mem/(96*1024**2+largest*12))))
    with ProcessPoolExecutor(workers) if workers>1 else __import__('contextlib').nullcontext() as pool:
        for p,count,stats,box in (pool.map(page_diff,jobs) if pool else map(page_diff,jobs)):
            if count:
                bad+=1
                print(f'p{p}: {count} changed pixels; box pt {box}; '+(f'share with channel diff >40: {stats[0]:.8%}, mean max-channel diff {stats[1]:.6f}, above reporting threshold {stats[0]>a.threshold}' if stats else 'geometry mismatch'))
    print(f'pages compared {n}, differing (including unmatched pages) {bad}, dpi {a.dpi}'); return int(bool(bad) or not n)


if __name__=='__main__': raise SystemExit(main())
