"""Restore matched DOCX SVG and plain rectangular raster photos into a new PDF (no Office). Requires pikepdf, PyMuPDF,
Pillow, lxml and numpy. Usage: upres_pdf_photos.py in.docx word.pdf out.pdf report.txt
[--max-ppi 1200] [--mean-tol 0.03]. Never upscale. Full success requires a bijection of
source draws and PDF placements, colour/alpha + geometry agreement, and a post-save pixel
check. Native detail is relative to the DOCX, NOT the original PPT; run svg_picture_restore
first. Nonrepeated ordinary Forms are followed with scoped resources, BBox and CTM.
Shared/repeated invocations, nonrectangular/unknown clips, inline images and unresolved
placements are deliberately uncovered. Inputs are never overwritten; no partial PDF on failure.
"""
import argparse
import io
import math
import re
import sys
import zlib
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

import numpy as np
import pikepdf as pk
import pymupdf as fitz
from PIL import Image

from svg_picture_restore import (SVG, ASVG, NUM, R, need, xml, rels, instances, read_image, raw_image,
    viewport, inch, image_matrix, parse_transform, match_score, capped, pixel_id, paths_new, log, parts_in_body)
from pdf_space_font_swap import save_checked

WP='{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def path_points(d):
    """A single closed M/L/H/V polygon; never interpret command operands as arbitrary pairs."""
    tokens=re.findall(rf'{NUM}|[A-Za-z]|[^\s,]',d or ''); out=[]; i=0; cmd=None; x=y=0.
    while i<len(tokens):
        if tokens[i].isalpha():cmd=tokens[i];i+=1
        need(cmd and cmd.upper() in ('M','L','H','V','Z'),'unsupported clip path command')
        typ=cmd.upper(); rel=cmd.islower()
        if typ=='Z':need(i==len(tokens) and len(out)>=3,'open/multiple clip subpaths');return out
        need((typ=='M')==(not out),'clip must use a single subpath')
        n=2 if typ in ('M','L') else 1
        vals=tokens[i:i+n];need(len(vals)==n and all(re.fullmatch(NUM,v) for v in vals),'invalid clip operands');i+=n
        a=float(vals[0]);b=float(vals[-1])
        if typ!='V':x=(x if rel else 0)+a
        if typ!='H':y=(y if rel else 0)+b
        out.append((x,y));cmd=('l' if rel else 'L') if typ=='M' else cmd
    raise ValueError('open clip path')


def coord(m,pts):
    return (m @ np.c_[pts,np.ones(len(pts))].T).T[:,:2]


def rect_points(cp):
    need(cp.tag==SVG+'clipPath' and cp.get('clipPathUnits','userSpaceOnUse')=='userSpaceOnUse' and len(cp)==1,'unsupported clip union/units')
    el=cp[0];need(not any(e.get(k) for e in (cp,el) for k in ('style','clip-path','mask','class','display')),'nested/styled clip')
    if el.tag==SVG+'rect':
        need(not el.get('rx') and not el.get('ry'),'rounded clip');x,y,w,h=(float(el.get(k,0)) for k in ('x','y','width','height'));pts=[(x,y),(x+w,y),(x+w,y+h),(x,y+h)]
    elif el.tag==SVG+'path':pts=path_points(el.get('d'))
    else:raise ValueError('unsupported clip shape')
    return coord(parse_transform(cp.get('transform')) @ parse_transform(el.get('transform')),pts)


def svg_photos(data,tag,extent=None):
    root=xml(data); out=[]; draws=instances(root)
    if not draws:return []
    ww,hh=inch(root.get('width')),inch(root.get('height')); display=extent or (ww*72,hh*72)
    to_pt=np.diag([display[0]/ww,display[1]/hh,1]) @ viewport(root)
    for i,(el,m,clips) in enumerate(draws,1):
        im=read_image(raw_image(el)); full=(0,0,*im.size); mat=m @ image_matrix(el,im); inv=np.linalg.inv(mat);box=np.array(full,dtype=float)
        for cp,cm in clips:
            pts=coord(inv @ cm,rect_points(cp));pts=np.round(pts,6)
            if len(pts)>1 and np.array_equal(pts[0],pts[-1]):pts=pts[:-1]
            need(len(pts)==4 and len(set(map(tuple,pts)))==4 and all(np.count_nonzero(a!=b)==1 for a,b in zip(pts,np.roll(pts,1,axis=0))),f'{tag}#{i}: nonrectangular clip')
            box[:2]=np.maximum(box[:2],pts.min(0));box[2:]=np.minimum(box[2:],pts.max(0))
        need(all(box[2:]>box[:2]),f'{tag}#{i}: fully clipped')
        rb=tuple(map(int,np.rint(box)))
        need(np.allclose(box,rb,atol=1e-5,rtol=0), f'{tag}#{i}: fractional-pixel clip unsupported')
        # Do not offer the full bitmap for a cropped SVG: without verifying a PDF vector
        # clip, equal full pixels would also pass if Word had silently lost the crop.
        for b in [rb]:
            pic=im if b==full else im.crop(b); geometry=to_pt @ mat
            # PDF's image transformation is on a unit square in image-axis order.
            corners=coord(geometry,[(b[0],b[1]),(b[2],b[1]),(b[2],b[3]),(b[0],b[3])]);need(np.all(corners>=-.001) and np.all(corners<=np.array(display)+.001), f'{tag}#{i}: implicit viewport crop not verified')
            axes=geometry[:2,:2] @ np.diag(pic.size); origin=coord(geometry,[b[:2]])[0]
            out.append(dict(tag=f'{tag}#{i}',pic=pic,box=b,axes=axes,origin=origin))
    return out


def docx_photos(path):
    with zipfile.ZipFile(path) as z:
        part='word/document.xml';root=xml(z.read(part)); targets=rels(z,part); out=[];seen=0; parts=set()
        for k,dr in enumerate(root.iter(W+'drawing'),1):
            refs=list(dr.iter(ASVG+'svgBlip'))
            if not refs:
                # Only a plain rectangular picture. Do not undo masks, cropping,
                # artistic effects, or changes to contrast and colour.
                a='{http://schemas.openxmlformats.org/drawingml/2006/main}'
                pics=list(dr.iter('{http://schemas.openxmlformats.org/drawingml/2006/picture}pic'))
                if not pics: continue
                need(len(pics)==1,'grouped raster drawing')
                pic=pics[0]
                blips=list(pic.iter(a+'blip'))
                sz=dr.find('.//'+WP+'extent')
                need(len(blips)==1 and sz is not None and not len(blips[0]),'raster effect or unresolved picture')
                target=targets[blips[0].get(R+'embed')]
                need(target.lower().endswith(('.png','.jpg','.jpeg')),'unsupported raster type')
                for e in pic.iter():
                    if e.tag==a+'prstGeom':need(e.get('prst')=='rect','masked picture')
                    if e.tag==a+'xfrm':need(all(e.get(attr) in (None,'0','false') for attr in ('rot','flipH','flipV')),'transformed picture')
                    if e.tag in (a+'srcRect',a+'fillRect'):need(not any(int(v) for v in e.attrib.values()),'cropped picture')
                    need(e.tag not in (a+'tile',a+'custGeom',a+'effectLst',a+'effectDag',a+'scene3d',a+'sp3d'),'unsupported drawing effect')
                im=read_image(z.read(target))
                dims=[int(sz.get(attr))/12700 for attr in ('cx','cy')]
                out.append(dict(tag=f'drawing{k}:{target}',pic=im,box=(0,0,*im.size),axes=np.diag(dims),
                                origin=np.zeros(2),drawing=k))
                continue
            sz=dr.find('.//'+WP+'extent');need(len(refs)==1 and sz is not None,'missing/ambiguous DOCX drawing extent')
            # Drawing-level crop / transform changes the coordinate basis used for matching.
            for e in dr.iter():
                if e.tag.endswith('}srcRect'):need(not any(int(v) for v in e.attrib.values()),'DOCX drawing crop unsupported')
                if e.tag.endswith('}xfrm'):need(not any(e.get(a) not in (None,'0','false') for a in ('rot','flipH','flipV')),'DOCX rotated/flipped figure unsupported')
            target=targets[refs[0].get(R+'embed')];parts.add(target);seen+=1
            vs=svg_photos(z.read(target),f'drawing{k}:{target}',tuple(int(sz.get(a))/12700 for a in ('cx','cy')))
            for v in vs:v['drawing']=k
            out.extend(vs)
        need(seen==len(parts_in_body(z)),'uncovered body SVG reference')
        for name in z.namelist():
            if name.lower().endswith('.svg') and name not in parts and list(xml(z.read(name)).iter(SVG+'image')):raise ValueError(f'uncovered non-body/orphan photo SVG: {name}')
        return out


def pdf_rgba(obj):
    need(str(obj.get('/ColorSpace')) in ('/DeviceRGB','/DeviceGray') and int(obj.get('/BitsPerComponent',0))==8,'unsupported PDF image colour space/depth')
    allowed={'/Type','/Subtype','/Length','/Filter','/DecodeParms','/Width','/Height','/BitsPerComponent','/ColorSpace','/SMask','/Interpolate','/Metadata','/Name'}
    need(not set(obj.keys())-allowed, f'unsupported PDF image rendering/structure attributes: {set(obj.keys())-allowed}')
    im=pk.PdfImage(obj).as_pil_image().convert('RGBA');mask=obj.get('/SMask')
    if mask is not None:
        need(str(mask.get('/ColorSpace'))=='/DeviceGray' and int(mask.get('/BitsPerComponent',0))==8 and not set(mask.keys())-(allowed-{'/SMask'}), 'unsupported soft mask')
        alpha=pk.PdfImage(mask).as_pil_image().convert('L');need(alpha.size==im.size,'different soft mask grid');im.putalpha(alpha)
    return im


def new_xobject(pdf,im,old):
    def stream(data,cs):
        s=pdf.make_stream(zlib.compress(data));s.Filter=pk.Name.FlateDecode;s.Type=pk.Name.XObject;s.Subtype=pk.Name.Image;s.Width=im.width;s.Height=im.height;s.BitsPerComponent=8;s.ColorSpace=pk.Name(cs);return s
    rgb=stream(im.convert('RGB').tobytes(),'/DeviceRGB')
    if im.getchannel('A').getextrema()!=(255,255):
        rgb.SMask=stream(im.getchannel('A').tobytes(),'/DeviceGray')
        if old.get('/SMask') is not None:
            for key in ('/Interpolate','/Metadata','/Name'):
                if key in old.SMask:rgb.SMask[key]=old.SMask[key]
    for key in ('/Interpolate','/Metadata','/Name'):
        if key in old:rgb[key]=old[key]
    return rgb


def matrix(values):
    a,b,c,d,e,f=map(float,values)
    m=np.array([[a,c,e],[b,d,f],[0.,0.,1.]])
    need(np.isfinite(m).all() and abs(np.linalg.det(m))>1e-14,'singular/nonfinite PDF matrix')
    return m


def rect_matrix(x,y,w,h):
    return matrix((w,0,0,h,x,y))


def pdf_occurrences(pdf,render,rows):
    """Interpret Do with its resource stack and raw CTM, then cross-check every leaf
    independently against MuPDF's rendered occurrence order, xref and oriented matrix."""
    out=[]
    calls=Counter()
    for pg,(page,rp) in enumerate(zip(pdf.pages,render),1):
        wants=[]
        def walk(stream,resources,ctm,clips,names,ancestors,effects):
            scopes=[];path=[]
            xobjs=resources.get('/XObject',{})
            for ins in pk.parse_content_stream(stream):
                op=str(ins.operator)
                if op=='q':scopes.append((ctm,clips.copy(),effects))
                elif op=='Q':
                    need(scopes,'unbalanced PDF graphics state');ctm,clips,effects=scopes.pop()
                elif op=='cm':ctm=ctm @ matrix(ins.operands)
                elif op=='re':
                    x,y,w,h=map(float,ins.operands)
                    path.append(ctm @ rect_matrix(x,y,w,h) if w and h else None)
                elif op in ('m','l','c','v','y','h'):path.append(None)
                elif op in ('W','W*'):clips.append(path[0] if len(path)==1 else None)
                elif op in ('n','S','s','f','F','f*','B','B*','b','b*'):path=[]
                elif op=='Tr' and int(ins.operands[0])>=4:clips.append(None)
                elif op=='gs':
                    gs=resources.get('/ExtGState',{})[ins.operands[0]]
                    if (str(gs.get('/SMask','/None'))!='/None' or str(gs.get('/BM','/Normal'))!='/Normal'
                        or float(gs.get('/ca',1))!=1 or any(k in gs for k in ('/TR','/TR2','/HT'))):effects=True
                elif op=='INLINE IMAGE':raise ValueError(f'p{pg}: inline image unsupported')
                if op!='Do':continue
                name=str(ins.operands[0]);chain=names+(name,)
                need(name in xobjs,f'p{pg}: unresolved scoped Do {chain}')
                obj=xobjs[name]
                if str(obj.Subtype)=='/Form':
                    key=obj.objgen
                    need(key not in ancestors and len(ancestors)<32,f'p{pg}: cyclic/deep Form {chain}')
                    calls[key]+=1
                    need(int(obj.get('/FormType',1))==1 and len(obj.get('/BBox',[]))==4,f'p{pg}: unsupported Form/BBox')
                    x0,y0,x1,y1=map(float,obj.BBox);need(x0<x1 and y0<y1,'invalid Form BBox')
                    child=ctm @ matrix(obj.get('/Matrix',[1,0,0,1,0,0]))
                    # A local resource dictionary is a separate namespace, not an overlay.
                    # A legacy Form without one inherits the caller's effective resources.
                    local=obj.Resources if '/Resources' in obj else resources
                    unsupported=any(k in obj for k in ('/Group','/Ref','/OC','/OPI','/StructParent','/StructParents','/PS'))
                    walk(obj,local,child,clips+[child @ rect_matrix(x0,y0,x1-x0,y1-y0)],chain,ancestors+(key,),effects or unsupported)
                    continue
                need(str(obj.Subtype)=='/Image','unknown XObject type')
                need(not effects,f'p{pg}: unsupported effects/structure above image {chain}')
                for clip in clips:
                    need(clip is not None,f'p{pg}: unsupported active PDF clip for {name}')
                    corners=coord(np.linalg.inv(clip) @ ctm,[(0,0),(1,0),(1,1),(0,1)])
                    need(np.all(corners>=-1e-6) and np.all(corners<=1.000001),f'p{pg}: active PDF clip cuts image {name}')
                wants.append((chain,ancestors,obj,ctm))
            need(not scopes,'unbalanced PDF graphics state')

        walk(page,page.Resources,np.eye(3),[],(),(),False)
        infos=rp.get_image_info(xrefs=True)
        need(len(wants)==len(infos),f'p{pg}: incomplete image inventory {len(wants)}/{len(infos)}')
        raw_to_page=matrix(rp.transformation_matrix)
        flip_y=matrix([1,0,0,-1,0,1])  # PDF image space -> native top-down sample rows
        for (chain,ancestors,obj,ctm),info in zip(wants,infos):
            name=' > '.join(chain)
            need(info['xref']==obj.objgen[0],f'p{pg}: ambiguous XObject identity for {name}')
            actual=matrix(info['transform'])
            need(np.allclose(raw_to_page @ ctm @ flip_y,actual,atol=.001,rtol=0),f'p{pg}: independent CTM check failed for {name}')
            axes=actual[:2,:2];sizes=tuple(np.linalg.norm(axes,axis=0)/72)
            before=(info['width']/sizes[0],info['height']/sizes[1]);rows.append(f'p{pg} {name} xref {obj.objgen[0]} input ppi XY {before[0]:.2f}, {before[1]:.2f}')
            out.append(dict(pg=pg,name=name,chain=chain,ancestors=ancestors,obj=obj,axes=axes,origin=actual[:2,2],sizes=sizes))
    for it in out:
        need(all(calls[k]==1 for k in it['ancestors']),f"p{it['pg']}: repeated/shared Form call above {it['name']}")
    return out


def replaced_resources(pdf,resources,edits):
    """Private resource tree for a single verified invocation. Never overwrite a shared
    dictionary or Form stream. Preserve original Form operators, matrix and BBox."""
    res=pk.Dictionary(resources);xs=pk.Dictionary(resources.XObject)
    for name,edit in edits.items():
        old=xs[name]
        if isinstance(edit,dict):
            clone=pdf.make_stream(old.read_bytes())
            for key,val in old.items():
                if str(key) not in ('/Length','/Filter','/DecodeParms','/Resources'):clone[key]=val
            local=old.Resources if '/Resources' in old else resources
            clone.Resources=replaced_resources(pdf,local,edit)
            xs[name]=clone
        else:
            xs[name]=new_xobject(pdf,edit,old)
    res.XObject=xs
    return res


def restore(docx,pdf_path,out,report,max_ppi=1200.,mean_tol=.03):
    paths_new([docx,pdf_path],[out,report]);rows=['Scope: source pixels = DOCX drawings; PPT provenance/sharpness requires separate upstream verification.'];done=[]
    try:
        need(0<mean_tol<=.05 and 0<max_ppi<=1200,'invalid comparison tolerance/ppi cap')
        variants=docx_photos(docx);expected={v['tag'] for v in variants}; matched=set();anchors=defaultdict(list)
        with pk.open(pdf_path) as pdf, fitz.open(pdf_path) as render:
            occ=pdf_occurrences(pdf,render,rows);counts=Counter(it['obj'].objgen for it in occ)
            need(occ and expected,f'no comparable photo inventory (SVG {len(expected)}, PDF {len(occ)})')
            for it in occ:
                obj=it['obj'];label=f"p{it['pg']} {it['name']}";need(counts[obj.objgen]==1,f'{label}: shared xref, {counts[obj.objgen]} placements not independently mapped')
                low=pdf_rgba(obj);scores=[]
                for v in variants:
                    if not np.allclose(v['axes'],it['axes'],rtol=.012,atol=.15):continue
                    src=v['pic'];a=src.getchannel('A');b=low.getchannel('A')
                    if (a.getextrema()==(255,255))!=(b.getextrema()==(255,255)):continue
                    alpha_delta=np.abs(np.asarray(a.resize(low.size,Image.Resampling.BOX),float)-np.asarray(b,float))/255
                    if alpha_delta.max()>.12:continue
                    scores.append((match_score(low,src),v))
                scores.sort(key=lambda e:e[0]);need(scores and scores[0][0]<=mean_tol,f'{label}: no verified colour/alpha/crop/transform match')
                err,v=scores[0];need(len(scores)==1 or scores[1][0]>max(err*1.65,err+.006),f'{label}: ambiguous source or crop');need(v['tag'] not in matched,'one source mapped twice');matched.add(v['tag'])
                anchors[v['drawing']].append((it['pg'],it['origin']-v['origin']))
                final,ppis=capped(v['pic'],[it['sizes']],max_ppi);ppi=ppis[0];done.append((it,final,v))
                rows.append(f"{label} <- {v['tag']} crop {v['box']} diff {err:.5f}; DOCX {v['pic'].size} -> {final.size}, output ppi XY {ppi[0]:.2f}, {ppi[1]:.2f}" + ('; LOW <300 ppi (native limit)' if min(ppi)<300 else ''))
            need(matched==expected,f'uncovered DOCX photo instances: {sorted(expected-matched)}')
            for drawing,items in anchors.items():
                pg,origin=items[0];need(all(p==pg and np.max(np.abs(v-origin))<=.75 for p,v in items),f'drawing {drawing}: inconsistent individual placements')
            trees=defaultdict(dict)
            for it,final,v in done:
                tree=trees[it['pg']]
                for name in it['chain'][:-1]:tree=tree.setdefault(name,{})
                leaf=it['chain'][-1];need(leaf not in tree,'duplicate resource invocation');tree[leaf]=final
            for pg,tree in trees.items():
                page=pdf.pages[pg-1];page.Resources=replaced_resources(pdf,page.Resources,tree)
            def check(tmp):
                with pk.open(tmp) as after,fitz.open(tmp) as rendered:
                    occ2=pdf_occurrences(after,rendered,[]);need(len(occ2)==len(done),'output placement inventory changed')
                    for (it,im,v),other in zip(done,occ2):
                        need(it['pg']==other['pg'] and it['name']==other['name'] and np.allclose(it['axes'],other['axes']) and np.allclose(it['origin'],other['origin']), 'output geometry changed')
                        need(pixel_id(im)==pixel_id(pdf_rgba(other['obj'])),'output RGB/alpha differs from capped DOCX pixels')
            save_checked(pdf,out,check)
        rows.append(f'{len(done)}/{len(occ)} PDF placements and {len(matched)}/{len(expected)} DOCX instances verified; reopened pixels match capped DOCX source exactly.')
    except Exception as exc:
        log(report,[*rows,f'UNCOVERED: {exc}; no verified PDF published']);raise
    log(report,rows);print(rows[-1])


# Compatibility with callers of the original four-argument entry point.
main = restore


if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('docx');p.add_argument('pdf');p.add_argument('out');p.add_argument('report');p.add_argument('--max-ppi',type=float,default=1200);p.add_argument('--mean-tol',type=float,default=.03);a=p.parse_args()
    try:restore(a.docx,a.pdf,a.out,a.report,a.max_ppi,a.mean_tol)
    except Exception as ex:print(f'UNCOVERED: {ex}',file=sys.stderr);sys.exit(2)
