"""Generate verified, paired PNG/SVG media using a private template-independent DOCX seed.
Usage: word_svg_fallback.py OUTDIR SVG WIDTH_PT HEIGHT_PT [SVG WIDTH_PT HEIGHT_PT ...]. New outputs only.
"""
import copy
import io
import math
import sys
import tempfile
from pathlib import Path
from lxml import etree as E
from word_safety import Docx,R,q,check,dump,outputs,resolve,xml
from word_com_guard import private_word,seed

A='http://schemas.openxmlformats.org/drawingml/2006/main'
ASVG='http://schemas.microsoft.com/office/drawing/2016/SVG/main'
WP='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
SVG='http://www.w3.org/2000/svg'
PIC='http://schemas.openxmlformats.org/drawingml/2006/picture'
EMBED='{%s}embed'%R


def dimensions(w,h):
    w,h=float(w),float(h); check(all(math.isfinite(x) and 0<x<=1500 for x in (w,h)),'invalid or unsupported Word picture size'); return w,h


def pair(docx,w=None,h=None):
    from PIL import Image
    pkg=Docx(docx); root=pkg.trees[pkg.main]
    drawings=list(root.iter(q('drawing'))); check(len(drawings)==1,'expected exactly one drawing in seed')
    drawing=drawings[0]; inline=drawing.find('{%s}inline'%WP); check(inline is not None and len(drawing)==1,'expected a single inline picture')
    blips=drawing.findall('.//{%s}pic/{%s}blipFill/{%s}blip'%(PIC,PIC,A)); check(len(blips)==1,'ambiguous picture/blip')
    blip=blips[0]; svgs=blip.findall('{%s}extLst/{%s}ext/{%s}svgBlip'%(A,A,ASVG)); check(len(svgs)==1,'SVG and fallback do not share a picture blip')
    extent=inline.find('{%s}extent'%WP); check(extent is not None,'missing picture extent')
    cx,cy=(int(extent.get(k)) for k in ('cx','cy')); check(min(cx,cy)>0,'nonpositive picture extent')
    xfrm=inline.find('.//{%s}spPr/{%s}xfrm'%(PIC,A))
    if xfrm is not None:
        inner=xfrm.find('{%s}ext'%A); check(inner is not None and all(abs(int(inner.get(k))-v)<=1270 for k,v in [('cx',cx),('cy',cy)]) and not any(xfrm.get(k) not in (None,'0','false') for k in ('rot','flipH','flipV')), 'picture transform disagrees with outer extent')
    if w is not None:
        w,h=dimensions(w,h); check(all(abs(int(extent.get(k))/12700-v)<=0.1 for k,v in [('cx',w),('cy',h)]),'Word changed picture size')
    ids=[el.get(EMBED) for el in (blip,svgs[0])]; data=[]
    for rid,content in zip(ids,['image/png','image/svg+xml']):
        typ,mode,target=pkg.rels[pkg.main][rid]; name=resolve(pkg.main,target)
        check(typ==R+'/image' and mode=='Internal' and pkg.types[name]==content,'unexpected picture relationship/content type')
        data.append(pkg.raw[name])
    with Image.open(io.BytesIO(data[0])) as im:
        check(im.format=='PNG' and min(im.size)>0,'invalid PNG'); pw,ph=im.size
        check(abs(pw*cy-ph*cx)<=cx+cy,'PNG fallback aspect ratio disagrees with drawing (beyond pixel rounding)'); im.verify()
    check(xml(data[1]).tag=='{%s}svg'%SVG,'invalid stored SVG')
    return copy.deepcopy(drawing),ids,*data


def extract(docx,stem,out):
    _,_,png,svg=pair(docx)
    with outputs([Path(out)/f'{stem}.fallback.png',Path(out)/f'{stem}.stored.svg']) as (p,s): p.write_bytes(png); s.write_bytes(svg)


def generate(app,work,svg,w,h,dst):
    svg=Path(svg).resolve(); w,h=dimensions(w,h); source=svg.read_bytes(); check(xml(source).tag=='{%s}svg'%SVG,'not an SVG')
    check(not Path(dst).exists(),'output seed already exists'); produced=Path(work)/'word-produced.docx'
    check(not produced.exists(),'private output collision')
    source_copy=Path(work)/'input.svg'; source_copy.open('xb').close(); source_copy.write_bytes(source)
    # Only open our own blank seed; Normal.dotm cannot supply pictures, existing content or page geometry.
    template=Path(work)/'blank.docx'; seed(template)
    doc=app.Documents.Open(str(template),False,True,False)
    try:
        page=doc.Sections.Item(1).PageSetup
        page.LeftMargin=12; page.RightMargin=12; page.TopMargin=12; page.BottomMargin=12
        page.PageWidth=max(144,w+32); page.PageHeight=max(144,h+48)
        rng=doc.Range(0,0); shp=doc.InlineShapes.AddPicture(str(source_copy),False,True,rng)
        shp.LockAspectRatio=0; shp.Width=w; shp.Height=h; shp.LockAspectRatio=-1; shp.AlternativeText=''; shp.Title=''
        doc.SaveAs2(str(produced),16,AddToRecentFiles=False)
    finally: doc.Close(0)
    return restore_source(produced,dst,source,w,h)


def restore_source(produced,dst,source,w,h):
    """One known picture from a private seed: preserve Word's paired fallback but use ORIGINAL SVG bytes."""
    import hashlib
    drawing,ids,png,stored=pair(produced,w,h); pkg=Docx(produced)
    name=resolve(pkg.main,pkg.rels[pkg.main][ids[1]][2]); pkg.write(dst,{name:source})
    fresh,newids,preview,original=pair(dst,w,h)
    check(ids==newids and preview==png and original==source and E.tostring(fresh)==E.tostring(drawing),'picture identity/extent/source readback mismatch')
    print(f'Original SVG SHA-256 {hashlib.sha256(original).hexdigest()}; paired PNG SHA-256 {hashlib.sha256(preview).hexdigest()}; Word rewrote SVG: {stored!=source}. PNG visual fidelity requires render review.')
    return fresh,newids,preview,original


def main(out,items):
    out=Path(out).resolve(); items=list(items); check(items,'no SVGs given'); out.mkdir(parents=True,exist_ok=True)
    allpaths=[]; jobs=[]
    for item in items:
        check(len(item)==3,'each SVG needs width and height'); svg,w,h=item; svg=Path(svg).resolve(); check(svg.is_file(),f'missing SVG: {svg}'); w,h=dimensions(w,h)
        stem=svg.stem.replace(' ','_'); allpaths.extend(out/(stem+s) for s in ('.docx','.fallback.png','.stored.svg')); jobs.append((svg,w,h))
    with outputs(allpaths) as stages, tempfile.TemporaryDirectory() as work, private_word(work) as app:
        for i,(svg,w,h) in enumerate(jobs):
            dst,p,s=stages[i*3:i*3+3]
            with tempfile.TemporaryDirectory(dir=work) as wd: _,_,png,stored=generate(app,wd,svg,w,h,dst)
            p.write_bytes(png); s.write_bytes(stored)

if __name__=='__main__':
    args=sys.argv[2:]; main(sys.argv[1],[args[i:i+3] for i in range(0,len(args),3)])
