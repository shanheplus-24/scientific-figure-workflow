"""Restore PPT source pixels to a *new* SVG folder, or transfer checked changes to a new DOCX.

svg_picture_restore.py deck.pptx svg_dir out_dir report [--name 'Supplementary Fig. {n:02d}.svg']
                   [--max-ppi 1200] [--min-sharp 0.8] [--slides 1,2]
svg_picture_restore.py --docx in.docx old_svg_dir changed_svg_dir out.docx report

--min-sharp is accepted for CLI compatibility; a sharpness ratio on a reduced grid is NOT
proof of native detail. Always use the identified native source (optionally downsampled).
PPI applies to the SVG's declared physical size, not the final Word placement. <300 ppi
is reported, never interpolated. Unknown effects/geometry/identity are not successes.
Output paths must be fresh. Exit 2 on uncovered/ambiguous input; do not publish partial files.
"""
import argparse
import base64
import hashlib
import io
import math
import os
import tempfile
from contextlib import contextmanager
import posixpath
import re
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

import numpy as np
from lxml import etree as E
from PIL import Image, ImageFilter

SVG = '{http://www.w3.org/2000/svg}'
XL = '{http://www.w3.org/1999/xlink}href'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
ASVG = '{http://schemas.microsoft.com/office/drawing/2016/SVG/main}'
NUM = r'[-+]?(?:\d*\.\d+|\d+\.?\d*)(?:[eE][-+]?\d+)?'


def need(test, reason):
    if not test:
        raise ValueError(reason)


def xml(data):
    root = E.fromstring(data, E.XMLParser(huge_tree=True, resolve_entities=False, no_network=True))
    need(not root.getroottree().docinfo.doctype, 'DOCTYPE not supported')
    return root


def paths_new(inputs, outputs):
    for p in map(Path, outputs):
        need(not p.exists() and not p.is_symlink(), f'output exists: {p}')
    names = [Path(p).resolve() for p in [*inputs, *outputs]]
    need(len(names) == len(set(names)), 'input/output path collision')


@contextmanager
def atomic_new(path):
    path=Path(path);fd,tmp=tempfile.mkstemp(prefix='.photo-check-',dir=path.parent)
    try:
        with os.fdopen(fd,'w+b') as f:yield f
        os.link(tmp,path)  # publish without overwriting a concurrently-created file
    finally:Path(tmp).unlink(missing_ok=True)


def write_new(path, data):
    with atomic_new(path) as f:f.write(data)


def log(path, rows):
    write_new(path, ('\n'.join(rows) + '\n').encode('utf-8'))


def href(el):
    a, b = el.get('href'), el.get(XL)
    need(not (a and b and a != b), 'conflicting href and xlink:href')
    return a or b or ''


def set_href(el, value):
    for key in ('href', XL):
        if key in el.attrib:
            el.set(key, value)


def raw_image(el):
    m = re.fullmatch(r'data:image/[\w.+-]+;base64,(.*)', href(el), re.S)
    need(m, 'non-embedded or missing image href')
    return base64.b64decode(''.join(m[1].split()), validate=True)


def read_image(data):
    with Image.open(io.BytesIO(data)) as im:
        need(getattr(im, 'n_frames', 1) == 1 and im.getexif().get(274, 1) == 1, 'animated/oriented image')
        need(im.mode in ('RGB', 'RGBA', 'L', 'LA', 'P', '1') and not im.info.get('icc_profile'),
             'uncalibrated conversion of colour profile/mode refused')
        return im.convert('RGBA')


def pixel_id(im):
    return im.size, hashlib.sha256(im.tobytes()).digest()


def numbers(s):
    need(re.fullmatch(rf'\s*{NUM}(?:[\s,]+{NUM})*\s*', s), f'invalid numbers: {s}')
    return [float(v) for v in re.findall(NUM, s)]


def trans(x, y):
    return np.array([[1., 0., x], [0., 1., y], [0., 0., 1.]])


def parse_transform(s):
    m = np.eye(3)
    while s and s.strip():
        z = re.match(r'\s*(\w+)\s*\(([^()]*)\)\s*,?\s*', s)
        need(z, 'unparsed SVG transform')
        name, vs = z.groups(); a = numbers(vs); s = s[z.end():]
        if name == 'matrix' and len(a) == 6:
            t = np.array([[a[0], a[2], a[4]], [a[1], a[3], a[5]], [0., 0., 1.]])
        elif name == 'translate' and len(a) in (1, 2):
            t = trans(a[0], a[1] if len(a) == 2 else 0)
        elif name == 'scale' and len(a) in (1, 2):
            t = np.diag([a[0], a[-1], 1.])
        elif name == 'rotate' and len(a) in (1, 3):
            c, d = math.cos(math.radians(a[0])), math.sin(math.radians(a[0]))
            t = np.array([[c, -d, 0.], [d, c, 0.], [0., 0., 1.]])
            if len(a) == 3: t = trans(*a[1:]) @ t @ trans(-a[1], -a[2])
        else:
            raise ValueError(f'unsupported transform: {name} {a}')
        m = m @ t
    return m


def inch(s):
    m = re.fullmatch(rf'({NUM})(in|mm|cm|pt|px)?', s or '')
    need(m, 'missing/unsupported physical SVG size')
    return float(m[1]) * {None:1/96, 'px':1/96, 'in':1, 'cm':1/2.54, 'mm':1/25.4, 'pt':1/72}[m[2]]


def viewport(root):
    w, h = inch(root.get('width')), inch(root.get('height'))
    vb = numbers(root.get('viewBox', f'0 0 {w*96} {h*96}'))
    need(len(vb) == 4 and min(w,h,vb[2],vb[3]) > 0, 'invalid viewBox')
    m = fit_view(w,h,vb[2],vb[3],root.get('preserveAspectRatio'))
    return m @ trans(-vb[0],-vb[1])


def fit_view(w,h,iw,ih,policy):
    need(min(w,h,iw,ih)>0, 'zero image extent')
    sx, sy = w/iw,h/ih
    if policy == 'none': return np.diag([sx,sy,1.])
    m = re.fullmatch(r'x(Min|Mid|Max)Y(Min|Mid|Max)(?: (meet))?', policy or 'xMidYMid meet')
    need(m, 'unsupported preserveAspectRatio')
    s = min(sx,sy); align={'Min':0.,'Mid':.5,'Max':1.}
    return trans((w-iw*s)*align[m[1]],(h-ih*s)*align[m[2]]) @ np.diag([s,s,1.])


def instances(root):
    """Enumerate rendered images including anonymous elements, nested use and target transforms.
    Matrix maps local image viewport to root; clip stack stores each clip's own user-space CTM."""
    byid = {}; result=[]
    for e in root.iter():
        if not isinstance(e.tag,str): continue
        need(e.tag not in {SVG+'style',SVG+'script', SVG+'foreignObject'}, 'CSS/script/foreignObject unsupported')
        if e.get('id'):
            need(e.get('id') not in byid, 'duplicate SVG id'); byid[e.get('id')] = e
    def walk(e, m, clips, stack):
        if not isinstance(e.tag,str): return
        tag=E.QName(e).localname
        if tag in ('defs','clipPath','metadata','desc','title'): return
        if tag not in ('svg','g','image','use','a'):
            need(not any(c.tag in (SVG+'image',SVG+'use') for c in e.iter()), f'unsupported image container: {tag}')
            return
        need(e is root or tag!='svg', 'nested SVG viewport unsupported')
        need(not any(e.get(k) for k in ('style','mask','filter','opacity','display','visibility','class','overflow')), 'unresolved image style/effect')
        m = m @ parse_transform(e.get('transform'))
        if e.get('clip-path'):
            c = re.fullmatch(r'url\(#([^()]+)\)',e.get('clip-path')); need(c and c[1] in byid,'unresolved clip')
            clips = clips+[(byid[c[1]],m)]
        if tag=='image': result.append((e,m,clips)); return
        if tag=='use':
            ref=href(e); need(ref.startswith('#') and ref[1:] in byid and ref not in stack,'unresolved/cyclic use')
            target=byid[ref[1:]]; need(target.tag not in (SVG+'symbol',SVG+'svg'), 'symbol viewport unsupported')
            walk(target,m @ trans(float(e.get('x',0)),float(e.get('y',0))),clips,stack|{ref}); return
        for child in e: walk(child,m,clips,stack)
    walk(root,np.eye(3),[],set())
    need({e for e,_,_ in result} == set(root.iter(SVG+'image')), 'unused image or unsupported indirect placement (pattern/mask/defs)')
    need(not any(True for _ in root.iter(SVG+'feImage')), 'SVG filter image not inventoried')
    return result


def image_matrix(el,im):
    return trans(float(el.get('x',0)),float(el.get('y',0))) @ fit_view(float(el.get('width')), float(el.get('height')), *im.size, el.get('preserveAspectRatio'))


def capped(im, sizes, maximum):
    """Every occurrence and both source-pixel axes constrain the common isotropic scale."""
    need(sizes and 0 < maximum <= 1200, 'invalid cap or no verified placement')
    scale=min([1.] + [n*maximum/p for s in sizes for n,p in zip(s,im.size)])
    dims=tuple(max(1,math.floor(p*scale+1e-8)) for p in im.size)
    ppis=[tuple(p/n for p,n in zip(dims,s)) for s in sizes]
    need(all(0 < x <= maximum+1e-6 for pp in ppis for x in pp), 'cap impossible at one pixel')
    return (im if dims==im.size else im.resize(dims,Image.Resampling.LANCZOS)), ppis


def thumb(im,size):
    a=np.asarray(im.resize(size,Image.Resampling.BOX).filter(ImageFilter.GaussianBlur(.6)),np.float32)/255
    return np.dstack([a[:,:,:3]*a[:,:,3:],a[:,:,3]])


def match_score(target,src):
    w,h=target.size
    if abs(math.log((src.width/src.height)/(w/h)))>.015: return float('inf')
    if (src.getchannel('A').getextrema()==(255,255)) != (target.getchannel('A').getextrema()==(255,255)):return float('inf')
    size=tuple(max(1, round(v*min(1,64/max(w,h)))) for v in (w,h))
    a,b=thumb(target,size),thumb(src,size)
    err=np.abs(a-b)
    return max(float(err.mean((0,1)).max()),float(np.quantile(err.max(2),.98))*.4,
               float(err.max())*.15)


def rels(z, part):
    d,n=posixpath.split(part); f=posixpath.join(d,'_rels',n+'.rels')
    if f not in z.namelist(): return {}
    return {r.get('Id'):posixpath.normpath(posixpath.join(d,r.get('Target'))).lstrip('/') for r in xml(z.read(f)) if r.get('TargetMode')!='External'}


def pictures(z,n,part):
    tree=xml(z.read(part)); targets=rels(z,part); result=[]
    for i,p in enumerate(tree.iter(P+'pic'),1):
        b=p.find('.//'+A+'blip'); rid=b.get(R+'embed') if b is not None else None
        need(rid in targets,f'slide {n} pic {i}: unresolved picture')
        src=read_image(z.read(targets[rid])); effects=[]
        for effect in b:
            if effect.tag==A+'extLst':
                # This flag selects the default DPI for sizing; the exported SVG supplies the actual placement.
                for ext in effect:need(ext.tag==A+'ext' and len(ext)==1 and ext[0].tag=='{http://schemas.microsoft.com/office/drawing/2010/main}useLocalDpi','unsupported blip extension')
            else:effects.append(effect)
        if effects:
            # Support exact RGB -> transparent only. A fitted recolouring/tolerance is not proof.
            need(len(effects)==1 and effects[0].tag==A+'clrChange','unsupported blip colour effect/extension')
            fr=effects[0].find(A+'clrFrom'+'/'+A+'srgbClr'); to=effects[0].find(A+'clrTo'+'/'+A+'srgbClr')
            need(fr is not None and not len(fr) and to is not None and len(to)==1 and to[0].tag==A+'alpha' and to[0].get('val')=='0','unsupported colour change')
            arr=np.array(src); arr[:,:,3][np.all(arr[:,:,:3]==list(bytes.fromhex(fr.get('val'))),axis=2)]=0;src=Image.fromarray(arr)
        variants=[src]; rect=p.find('.//'+A+'srcRect')
        if rect is not None:
            l,t,r,bottom=[int(rect.get(k,0))/100000 for k in 'ltrb']; box=tuple(round(v) for v in (l*src.width,t*src.height,(1-r)*src.width,(1-bottom)*src.height))
            need(box[2]>box[0] and box[3]>box[1],'invalid PPT crop'); variants.append(src.crop(box))
        xf=p.find('.//'+A+'xfrm'); flip=lambda k: xf is not None and xf.get(k) in ('1','true')
        if flip('flipH') or flip('flipV'):
            op=Image.Transpose.ROTATE_180 if flip('flipH') and flip('flipV') else Image.Transpose.FLIP_LEFT_RIGHT if flip('flipH') else Image.Transpose.FLIP_TOP_BOTTOM
            variants += [v.transpose(op) for v in variants]
        unique={pixel_id(v):v for v in variants}
        result.extend((i,targets[rid],v) for v in unique.values())
    return result


def restore(deck,svg_dir,out_dir,report,pattern,max_ppi,min_sharp,slides):
    old, dest=Path(svg_dir),Path(out_dir); need(old.resolve()!=dest.resolve(),'input/output folders coincide')
    paths_new([deck],[report]); rows=[]; outputs={}; covered=0; total=0
    try:
        need(not dest.exists() or (dest.is_dir() and not any(dest.iterdir())), 'SVG output folder must be new or empty')
        with zipfile.ZipFile(deck) as z:
            from _cd_slides import slide_order
            order=slide_order(z); ns=slides or list(range(1,len(order)+1))
            need(ns and len(ns)==len(set(ns)) and all(1<=n<=len(order) for n in ns), 'empty/duplicate/out-of-range slide selection')
            for n in ns:
                name=pattern.format(n=n);need(Path(name).name==name,'invalid output name'); f=old/name
                root=xml(f.read_bytes()); draws=instances(root); pics=pictures(z,n,order[n-1]); matched=set(); changed=False
                geo=defaultdict(list); units=viewport(root) if draws else None
                for el,m,_ in draws: geo[el].append(units @ m)
                total+=len(draws)
                for k,(el,mats) in enumerate(geo.items(),1):
                    orig=read_image(raw_image(el)); cand=sorted([(match_score(orig,v),idx,media,v) for idx,media,v in pics],key=lambda t:t[0]); tag=f'{name} image {k}'
                    need(cand and cand[0][0]<=.048,f'{tag}: no colour/alpha match')
                    err,i,media,src=cand[0]; need(len(cand)==1 or cand[1][0]>max(err*1.65,err+.006),f'{tag}: ambiguous sources/crops')
                    matched.add(i); sizes=[]
                    for m in mats:
                        mat=(m @ image_matrix(el,orig))[:2,:2]; sizes.append(tuple(np.linalg.norm(mat,axis=0)*orig.size))
                    out,ppis=capped(src,sizes,max_ppi)
                    for j,m in enumerate(mats):
                        before=m @ image_matrix(el,orig) @ np.diag([*orig.size,1.]); after=m @ image_matrix(el,out) @ np.diag([*out.size,1.])
                        need(np.allclose(before,after,rtol=1e-5,atol=1e-5),f'{tag}: restore would change the visible image extent')
                        ppis[j]=tuple(out.size/np.linalg.norm(after[:2,:2],axis=0));need(max(ppis[j])<=max_ppi+1e-6,'encoded placement exceeds ppi cap')
                    if pixel_id(orig)!=pixel_id(out):
                        buf=io.BytesIO();out.save(buf,'PNG');set_href(el,'data:image/png;base64,'+base64.b64encode(buf.getvalue()).decode());changed=True
                    need(pixel_id(read_image(raw_image(el)))==pixel_id(out),'encoded pixels differ from capped PPT source')
                    rows.append(f'{tag}: PPT {media} pic {i}, colour/alpha diff {err:.4f}; source {src.size} -> {out.size}; verified pixels; ppi XY {ppis}' + ('; LOW <300 ppi' if min(map(min,ppis))<300 else '')); covered+=len(mats)
                need(matched=={p[0] for p in pics},f'{name}: uncovered PPT picture instances')
                if changed:
                    need(name not in outputs,'duplicate output name'); outputs[name]=E.tostring(root,encoding='utf-8')
        need(total>0,'no rendered image instances to verify')
        dst=[dest/n for n in outputs];paths_new([deck,*[old/n for n in outputs]],[*dst,report]);dest.mkdir(parents=True,exist_ok=True)
        for name,data in outputs.items():write_new(dest/name,data)
        rows.append(f'{covered}/{total} rendered image instances verified against PPT source; {len(outputs)} changed SVGs')
    except Exception as exc:
        log(report,[*rows,f'UNCOVERED: {exc}']); raise
    log(report,rows);print(rows[-1])


def parts_in_body(z):
    part='word/document.xml'; tree=xml(z.read(part)); targets=rels(z,part)
    for name in z.namelist():
        if name.startswith('word/') and name.endswith('.xml') and name!=part:
            need(next(xml(z.read(name)).iter(ASVG+'svgBlip'),None) is None,f'non-body SVG reference: {name}')
    return [targets[b.get(R+'embed')] for b in tree.iter(ASVG+'svgBlip')]


def fingerprint(root):
    return E.tostring(root,method='c14n',with_comments=False)


def apply_docx(docx,old_dir,new_dir,out,report,part_map=None):
    paths_new([docx],[out,report]);need(Path(old_dir).resolve()!=Path(new_dir).resolve(),'same SVG folders')
    rows=[]
    try:
        oldfiles={p.name:p for p in Path(old_dir).glob('*.svg')}; changed={p.name:p for p in Path(new_dir).glob('*.svg')};need(changed and changed.keys()<=oldfiles.keys(),'missing old/new SVGs')
        manifest={}; updates={}; count=0
        for name,f in oldfiles.items():
            root=xml(f.read_bytes()); nodes=list(root.iter(SVG+'image')); seq=tuple(hashlib.sha256(raw_image(el)).digest() for el in nodes)
            manifest[name]=(seq,fingerprint(root)); patch={}
            if name in changed:
                new=xml(changed[name].read_bytes()); nn=list(new.iter(SVG+'image'));need(len(nodes)==len(nn),'image topology changed')
                for k,(a,b) in enumerate(zip(nodes,nn)):
                    if raw_image(a)!=raw_image(b):patch[k]=href(b);set_href(b,href(a))
                need(fingerprint(root)==fingerprint(new),f'{name}: non-photo changes in SVG')
            if patch:updates[name]=patch;count+=len(patch)
        need(count>0,'no changed photo nodes to transfer')
        explicit={}
        if part_map is not None:
            import json
            explicit=json.loads(Path(part_map).read_text(encoding='utf-8-sig'))
            need(isinstance(explicit,dict) and set(explicit)==set(updates) and len(set(explicit.values()))==len(explicit), 'part map must identify every changed file exactly once')
        with zipfile.ZipFile(docx) as zi:
            need(len(zi.namelist())==len(set(zi.namelist())),'duplicate ZIP parts'); used=set(); replacements={};done=0
            for part,multiplicity in Counter(parts_in_body(zi)).items():
                data=zi.read(part); root=xml(data); nodes=list(root.iter(SVG+'image')); seq=tuple(hashlib.sha256(raw_image(el)).digest() for el in nodes)
                choices=[n for n,(s,_) in manifest.items() if s==seq]
                if explicit:
                    requested=[n for n,p in explicit.items() if p==part]
                    if not requested: continue
                    need(requested[0] in choices,f'{part}: explicit part map disagrees with old image sequence'); choices=requested
                else:
                    if not (set(choices)&updates.keys()): continue
                    choices=[n for n in choices if manifest[n][1]==fingerprint(root)]
                need(len(choices)==1,f'{part}: ambiguous or unverified SVG part identity; use --part-map for a Word-reserialized part');name=choices[0]
                if name not in updates:continue
                if manifest[name][1]!=fingerprint(root):
                    for k in updates[name]:
                        need(seq.count(seq[k])==1, f'{part}: repeated old pixels in reserialized part, node identity unproved')
                need(multiplicity==1,f'{part}: shared DOCX SVG part, {multiplicity} placements not mapped independently')
                need(name not in used,f'{name}: maps to multiple DOCX parts');used.add(name)
                for k,value in updates[name].items():set_href(nodes[k],value); done+=1; rows.append(f'{part} image {k+1} <- {name}')
                replacements[part]=E.tostring(root,encoding='utf-8')
            need(done==count and used==updates.keys(),f'not all changed SVG nodes mapped: {done}/{count}')
            with atomic_new(out) as stream:
                with zipfile.ZipFile(stream,'w') as zo:
                    for info in zi.infolist(): zo.writestr(info,replacements[info.filename] if info.filename in replacements else zi.read(info))
                with zipfile.ZipFile(stream) as check:
                    need(check.testzip() is None and all(check.read(n)==v for n,v in replacements.items()), 'DOCX output verification failed')
        rows.append(f'{done}/{count} changed image nodes in {len(used)} DOCX SVG parts')
    except Exception as exc:
        log(report,[*rows,f'UNCOVERED: {exc}']);raise
    log(report,rows);print(rows[-1])


if __name__=='__main__':
    try:
        if sys.argv[1:2]==['--docx']:
            p=argparse.ArgumentParser();p.add_argument('docx');p.add_argument('old_dir');p.add_argument('new_dir');p.add_argument('out');p.add_argument('report');p.add_argument('--part-map',help='JSON {old SVG filename: verified DOCX part path} for Word-reserialized parts');apply_docx(**vars(p.parse_args(sys.argv[2:])))
        else:
            p=argparse.ArgumentParser();p.add_argument('deck');p.add_argument('svg_dir');p.add_argument('out_dir');p.add_argument('report');p.add_argument('--name',default='Supplementary Fig. {n:02d}.svg');p.add_argument('--max-ppi',type=float,default=1200);p.add_argument('--min-sharp',type=float,default=.8);p.add_argument('--slides',default='');a=p.parse_args()
            restore(a.deck,a.svg_dir,a.out_dir,a.report,a.name,a.max_ppi,a.min_sharp,[int(n) for n in a.slides.split(',') if n])
    except Exception as exc:print(f'UNCOVERED: {exc}',file=sys.stderr);sys.exit(2)
