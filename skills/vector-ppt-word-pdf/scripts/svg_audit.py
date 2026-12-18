"""Audit SVG text runs, drawn image instances (both pixel axes) and strokes at physical size.
Usage: svg_audit.py figure.svg|directory|document.docx [...] [--expect-pt 7,8] [--detail]
CHECK, unsupported SVG features and empty input return nonzero. Ppi is not a sharpness test.
"""
import argparse
import base64
import io
import math
import re
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
import numpy as np
from lxml import etree as E
from PIL import Image
from house_profile import load_profile
from prep_word_svgs import FontIndex, font_files, svg_extents

S = '{http://www.w3.org/2000/svg}'
XL = '{http://www.w3.org/1999/xlink}href'
UNITS = {'':1,'px':1,'pt':96/72,'mm':96/25.4,'cm':96/2.54,'in':96,'pc':16}


def length(s):
    m = re.fullmatch(r'\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)([a-z]*)\s*', s or '')
    if not m or m[2] not in UNITS: raise ValueError(f'unsupported length {s!r}')
    return float(m[1])*UNITS[m[2]]


def parse_transform(s):
    """Linear component; translation and rotation centres do not affect physical lengths."""
    M=np.eye(2); pos=0
    for m in re.finditer(r'([A-Za-z]+)\s*\(([^()]*)\)',s or ''):
        if s[pos:m.start()].strip(' ,\t\r\n'): raise ValueError(f'unsupported transform {s}')
        pos=m.end(); k=m[1]; v=list(map(float,re.split(r'[\s,]+',m[2].strip())))
        if k=='matrix' and len(v)==6: mat=np.array([[v[0],v[2]],[v[1],v[3]]])
        elif k=='translate' and len(v) in (1,2): mat=np.eye(2)
        elif k=='scale' and len(v) in (1,2): mat=np.diag([v[0],v[-1]])
        elif k=='rotate' and len(v) in (1,3):
            t=math.radians(v[0]); mat=np.array([[math.cos(t),-math.sin(t)],[math.sin(t),math.cos(t)]])
        elif k in ('skewX','skewY') and len(v)==1:
            mat=np.eye(2); mat[(0,1) if k=='skewX' else (1,0)]=math.tan(math.radians(v[0]))
        else: raise ValueError(f'unsupported transform {s}')
        M=M@mat
    if (s or '')[pos:].strip(' ,\t\r\n') or not np.isfinite(M).all(): raise ValueError(f'invalid transform {s}')
    return M


def allowed_cmap(families, dirs):
    idx=FontIndex(font_files(dirs)); have=set(); missing=[]
    for fam in families:
        tables=[r[1] for b in (False,True) for i in (False,True) if (r:=idx.resolve(fam,b,i)) and r[1]]
        if not tables: missing.append(fam)
        for table in tables: have.update(table)
    return have,missing


def viewport(sx,sy,par):
    if min(sx,sy)<=0: raise ValueError('zero/negative viewport')
    if par=='none': return np.diag([sx,sy])
    if not re.fullmatch(r'x(?:Min|Mid|Max)Y(?:Min|Mid|Max)(?:\s+(?:slice|meet))?',par): raise ValueError(f'unsupported aspect ratio {par}')
    return np.eye(2)*(max if par.endswith('slice') else min)(sx,sy)


def inspect_svg(data,extent_pt=None,divisor=1):
    root=E.fromstring(data,E.XMLParser(resolve_entities=False, huge_tree=True))
    if root.tag!=S+'svg': raise ValueError('not SVG')
    vb=root.get('viewBox'); v=list(map(float,re.split(r'[\s,]+',vb.strip()))) if vb else None
    if v is not None and (len(v)!=4 or min(v[2:])<=0): raise ValueError('invalid viewBox')
    dims=extent_pt or tuple(length(root.get(k))*.75/divisor for k in ('width','height'))
    ref=v[2:] if v else [length(root.get(k)) for k in ('width','height')]
    base=viewport(dims[0]/ref[0],dims[1]/ref[1],root.get('preserveAspectRatio','xMidYMid meet'))
    ids={}; issues=set(); runs=[]; pics=[]; widths=[]; visited=0
    for el in root.iter():
        if not isinstance(el.tag,str): continue
        if el.tag==S+'style' or el.get('class'): issues.add('UNVERIFIED CSS cascade')
        if el.get('id'):
            if el.get('id') in ids: raise ValueError('duplicate SVG id')
            ids[el.get('id')]=el
    def walk(el,M,style,stack=(),transparent=False):
        nonlocal visited
        if not isinstance(el.tag,str): return
        visited+=1
        if visited>500000: raise ValueError('instance budget exceeded')
        kind=E.QName(el).localname
        if kind in ('defs','clipPath','mask','title','desc','metadata','style','linearGradient','radialGradient','pattern','marker'): return
        if el is not root and kind in ('svg','symbol'): issues.add('UNVERIFIED nested viewport/symbol'); return
        st=dict(style); st.update(el.attrib)
        for entry in (el.get('style') or '').split(';'):
            if entry.strip():
                k,v=entry.split(':',1); st[k.strip()]=v.strip()
        if 'transform' in (el.get('style') or ''): issues.add('UNVERIFIED CSS transform')
        if st.get('display')=='none': return
        transparent=transparent or float(st.get('opacity','1'))==0
        M=M@parse_transform(el.get('transform'))
        if kind=='use':
            h=el.get('href') or el.get(XL) or ''
            if not h.startswith('#') or h[1:] not in ids or h in stack: raise ValueError(f'unresolved or cyclic use {h}')
            target=ids[h[1:]]
            # use width/height size a referenced svg/symbol viewport, not an
            # ordinary referenced image/path. Nested viewports are rejected below.
            walk(target,M,st,stack+(h,),transparent); return
        scales=np.linalg.norm(M,axis=0)
        if min(scales)<=0: raise ValueError('singular transform')
        if kind in ('text','tspan'):
            def part(text):
                if not text: return
                visible=(not transparent and st.get('visibility') not in ('collapse','hidden') and
                         ((float(st.get('fill-opacity','1'))>0 and st.get('fill')!='none') or
                          (st.get('stroke','none')!='none' and float(st.get('stroke-opacity','1'))>0)))
                family=st.get('font-family','').split(',')[0].strip(' \"\''); size=st.get('font-size')
                if visible and (not family or not size): issues.add('UNVERIFIED missing font size/family')
                runs.append((family,length(size)*scales[1] if size else 0,text,visible))
            part(el.text)
            for child in el:
                if child.tag!=S+'tspan': issues.add('UNVERIFIED non-tspan text child')
                walk(child,M,st,stack,transparent); part(child.tail)
            return
        if kind=='image' and not transparent and st.get('visibility')!='hidden':
            href=el.get('href') or el.get(XL) or ''
            if not re.match(r'data:image/[^;,]+;base64,',href): issues.add('UNVERIFIED linked image'); return
            with Image.open(io.BytesIO(base64.b64decode(href.split(',',1)[1]))) as im: pw,ph=im.size
            P=M@viewport(length(el.get('width'))/pw,length(el.get('height'))/ph,el.get('preserveAspectRatio','xMidYMid meet'))
            pics.append(tuple(72/np.linalg.norm(P,axis=0))); return
        if kind not in ('svg','g','line','polyline','polygon','rect','ellipse','circle','path','a'): issues.add(f'UNVERIFIED element {kind}')
        if kind not in ('svg','g','a') and st.get('stroke','none')!='none' and not transparent:
            if 'stroke-width' not in st: issues.add('stroked element without stroke-width')
            singular=np.linalg.svd(M,compute_uv=False)
            if not np.isclose(*singular) or st.get('vector-effect','none')!='none': issues.add('UNVERIFIED nonuniform or non-scaling stroke')
            widths.append(length(st.get('stroke-width','1'))*min(singular))
        for child in el: walk(child,M,st,stack,transparent)
    walk(root,base,{})
    return runs,pics,widths,issues


def audit(name,data,extent_pt,a,total):
    runs,pics,widths,issues=inspect_svg(data,extent_pt,a.k if extent_pt is None and a.prepared else 1)
    foreign=defaultdict(set); sizes=Counter(); visible=Counter(); invisible=Counter()
    for fam,size,txt,vis in runs:
        (visible if vis else invisible)[fam]+=len(txt)
        if not vis: continue
        sizes[round(size,3)]+=1
        if a.expect_pt and not any(abs(size-e)<.01 for e in a.expect_pt): issues.add(f'unexpected font size {size:.3f} pt')
        if fam.casefold() not in a.allow: foreign[fam].update(map(ord,txt))
    if invisible and not visible: issues.add('no visible text; only invisible text found')
    for fam,cps in foreign.items():
        if a.have is None: a.have,a.missing_families=allowed_cmap(a.allow_names,a.font_dir)
        if cps & a.have: issues.add(f'unnecessary fallback {fam}')
        elif a.missing_families: issues.add(f'UNVERIFIED fallback {fam}')
    for px,py in pics:
        if min(px,py)<a.min_ppi-.001 or max(px,py)>a.max_ppi+.001: issues.add(f'image density outside bounds: {px:.1f} x {py:.1f} ppi')
    if any(0<w<.985*.872/a.k for w in widths): issues.add('thin strokes below Word floor')
    total['flagged']+=bool(issues)
    print(f'{name}: '+('; '.join(sorted(issues)) if issues else 'ok'))
    if a.detail or issues: print(f'  visible {dict(visible)}, invisible {dict(invisible)}, sizes pt {dict(sizes)}, stroke widths {sorted(set(widths))[:8]}, image axes ppi {pics}')


def main():
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('paths',nargs='+'); ap.add_argument('--profile',default='default'); ap.add_argument('--allow'); ap.add_argument('--expect-pt',default=''); ap.add_argument('--min-ppi',type=float); ap.add_argument('--k',type=float); ap.add_argument('--prepared',action='store_true'); ap.add_argument('--font-dir',action='append',default=[]); ap.add_argument('--detail',action='store_true')
    a=ap.parse_args(); prof=load_profile(a.profile); a.allow_names=[x.strip() for x in (a.allow.split(',') if a.allow else prof['fonts']['allowed'])]; a.allow={f.casefold() for f in a.allow_names}; a.have=None
    a.expect_pt=[float(x) for x in a.expect_pt.split(',') if x]; a.k=prof['pdf']['k'] if a.k is None else a.k
    a.min_ppi=prof['pdf']['photo_ppi_report_below'] if a.min_ppi is None else a.min_ppi; a.max_ppi=prof['pdf'].get('photo_ppi_max') or math.inf
    if not math.isfinite(a.k) or a.k<=0: ap.error('invalid k')
    n=0; total=Counter()
    for p in map(Path,a.paths):
        if p.suffix.lower()=='.docx':
            with zipfile.ZipFile(p) as z:
                ext,warn=svg_extents(z)
                for w in warn: print('UNVERIFIED',w); total['flagged']+=1
                for m in sorted(x for x in z.namelist() if x.startswith('word/media/') and x.endswith('.svg')):
                    if m not in ext: print('UNVERIFIED drawing extent:',m); total['flagged']+=1; continue
                    audit(m,z.read(m),tuple(v*.75 for v in ext[m]),a,total); n+=1
        else:
            for f in sorted(p.glob('*.svg')) if p.is_dir() else [p]: audit(str(f),f.read_bytes(),None,a,total); n+=1
    print(f'SVGs audited {n}, CHECK {total["flagged"]}'); return int(not n or bool(total['flagged']))


if __name__=='__main__':
    raise SystemExit(main())
