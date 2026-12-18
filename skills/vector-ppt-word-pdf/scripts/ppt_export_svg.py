"""Export vector-only slide selections through PowerPoint. --ppi is a coordinate grid,
NOT a photo-resolution setting. UI and COM can both resample/blur photos. Bitmap-bearing
exports are rejected unless --text-donor is explicit; those are for text transplant only
(the requested donor is saved, but exit 2 prevents automatic release as a verified SVG).
Usage: ppt_export_svg.py deck.pptx output_dir slide [...] [--ppi 500] [--name 'Fig {n}.svg']
No existing file is opened by PowerPoint: a temporary copy is opened read-only, without
a window; only that presentation is closed. Never calls Application.Quit().
"""
import argparse
import math
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory
from lxml import etree as E
from _cd_outputs import outputs

S='{http://www.w3.org/2000/svg}'


def fix_root(p,ppi,expected_pt=None,text_donor=False):
    if not math.isfinite(ppi) or ppi<=0: raise ValueError('invalid coordinate grid')
    root=E.fromstring(p.read_bytes(),E.XMLParser(huge_tree=True,resolve_entities=False))
    if root.tag!=S+'svg' or root.get('viewBox'): raise ValueError('UNVERIFIED export coordinate system')
    w,h=(float(root.get(k)) for k in ('width','height'))
    if not all(math.isfinite(v) and v>0 for v in (w,h)): raise ValueError('invalid size')
    # Export is always called at its native size (no ScaleWidth/ScaleHeight).
    # Its root is the exported *ink* viewport in 96 logical px; a multi-shape
    # range can return msoTriStateMixed (-2147483648) for its geometry. Even a
    # single rotated, outlined or shadowed shape need not equal its ink bounds.
    # A caller doing a calibration may supply an independently known ink extent.
    if expected_pt is not None:
        if any(not math.isfinite(v) or v<=0 for v in expected_pt): raise ValueError('not a physical ink extent')
        if any(abs(v*.75-ref)>.75+1e-6 for v,ref in zip((w,h),expected_pt)): raise ValueError('native export differs by more than one logical pixel from calibrated ink bounds')
    if not text_donor and any(True for _ in root.iter(S+'image')): raise ValueError('UNVERIFIED embedded raster; --ppi cannot validate source pixels')
    factor=ppi/96
    root.set('width',f'{w/96*25.4:.9f}mm'); root.set('height',f'{h/96*25.4:.9f}mm'); root.set('viewBox',f'0 0 {w*factor:.9f} {h*factor:.9f}')
    group=E.Element(S+'g', transform=f'scale({factor:.12g})'); group.extend(list(root)); root.append(group)
    p.write_bytes(E.tostring(root,encoding='utf-8')); return w*factor,h*factor


def export_native(rng,p,ppi,text_donor=False):
    rng.Export(str(p),6)
    return fix_root(p,ppi,text_donor=text_donor)


def main():
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('pptx'); ap.add_argument('out'); ap.add_argument('slides',nargs='+',type=int); ap.add_argument('--ppi',type=float,default=500); ap.add_argument('--exclude',action='append',default=[]); ap.add_argument('--name',default='Slide {n:02d}.svg'); ap.add_argument('--text-donor',action='store_true'); a=ap.parse_args()
    if not math.isfinite(a.ppi) or a.ppi<=0 or min(a.slides)<1: ap.error('invalid grid/slide')
    out=Path(a.out).resolve(); out.mkdir(parents=True,exist_ok=True)
    names=[(out/a.name.format(n=n)).resolve() for n in a.slides]
    if any(p.parent!=out or p.suffix.lower()!='.svg' for p in names): ap.error('new SVG names must be in output directory')
    with outputs(*names) as staged, TemporaryDirectory() as tmp:
        copy=Path(tmp)/Path(a.pptx).name; shutil.copyfile(a.pptx,copy)
        import comtypes.client as cc
        app=cc.CreateObject('PowerPoint.Application'); pres=app.Presentations.Open(str(copy),True,False,False)
        try:
            for n,p in zip(a.slides,staged):
                sl=pres.Slides(n); keep=[]
                for k in range(1,sl.Shapes.Count+1):
                    s=sl.Shapes(k); text=s.TextFrame.TextRange.Text if s.HasTextFrame and s.TextFrame.HasText else ''
                    if not any(text.startswith(x) for x in a.exclude): keep.append(k)
                if not keep: raise ValueError(f'slide {n}: empty selection')
                rng=sl.Shapes.Range(keep)
                grid=export_native(rng,p,a.ppi,a.text_donor)
                print(f'slide {n}: native export viewport, coordinate grid {grid}; '+('text donor only; image fidelity NOT verified' if a.text_donor else 'no image elements'))
        finally: pres.Close()
    # A donor may still be useful for text transplant, but must never be
    # promoted by a caller expecting a verified publication SVG.
    return 2 if a.text_donor else 0


if __name__=='__main__': raise SystemExit(main())
