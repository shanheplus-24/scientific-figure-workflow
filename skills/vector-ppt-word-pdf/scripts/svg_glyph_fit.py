"""Verify a simple figure's visible glyphs, direction and positions in a PDF.
Usage: svg_glyph_fit.py prepared.docx imageN.svg page file.pdf [more.pdf ...]
Scale is fixed by the DOCX drawing extent/viewBox. Only translation is fitted. A match
requires the expected embedded font's actual cmap/GID and the complete sequence; absent
cmaps, ambiguous windows and unsupported SVG text are UNVERIFIED, never a zero exit.
"""
import io
import re
import sys
import zipfile
from collections import defaultdict
import numpy as np
import pymupdf
from fontTools.ttLib import TTFont
from lxml import etree as E
from prep_word_svgs import svg_extents
from svg_audit import S, viewport


def transform(s):
    M=np.eye(3); pos=0
    for m in re.finditer(r'([A-Za-z]+)\s*\(([^()]*)\)',s or ''):
        if s[pos:m.start()].strip(' ,\t\n\r'): raise ValueError('unparsed transform')
        pos=m.end(); v=list(map(float,re.split(r'[\s,]+',m[2].strip()))); t=np.eye(3)
        if m[1]=='translate' and len(v) in (1,2): t[:2,2]=[v[0],v[1] if len(v)>1 else 0]
        elif m[1]=='matrix' and len(v)==6: t[:2]=[[v[0],v[2],v[4]],[v[1],v[3],v[5]]]
        elif m[1]=='scale' and len(v) in (1,2): t[0,0],t[1,1]=v[0],v[-1]
        elif m[1]=='rotate' and len(v) in (1,3):
            a=np.radians(v[0]); t[:2,:2]=[[np.cos(a),-np.sin(a)],[np.sin(a),np.cos(a)]]
            if len(v)==3: t[:2,2]=v[1:]-t[:2,:2]@v[1:]
        else: raise ValueError(f'unsupported transform {s}')
        M=M@t
    if (s or '')[pos:].strip(' ,\t\n\r'): raise ValueError('unparsed transform')
    return M


def wanted(data,extent):
    root=E.fromstring(data,E.XMLParser(huge_tree=True)); vb=list(map(float,re.split(r'[\s,]+',root.get('viewBox','').strip())))
    if any(el.tag in (S+'style',S+'use',S+'textPath') or el.get('class') or (el is not root and el.tag==S+'svg') for el in root.iter()): raise ValueError('unsupported CSS, use or nested viewport')
    P=viewport(extent[0]*.75/vb[2],extent[1]*.75/vb[3],root.get('preserveAspectRatio','xMidYMid meet')); result=[]
    for el in root.iter(S+'text'):
        chain=[*reversed(list(el.iterancestors())),el]; attrs={}; M=np.eye(3)
        if any('style' in e.attrib or any(k in e.attrib for k in ('dx','dy','rotate','textLength','writing-mode','text-anchor','direction')) for e in chain) or len(el): raise ValueError('unsupported text layout')
        if any(e.tag in (S+'defs',S+'mask',S+'clipPath') or float(e.get('opacity','1'))==0 or e.get('display')=='none' for e in chain): continue
        for e in chain: attrs.update(e.attrib); M=M@transform(e.get('transform'))
        if attrs.get('visibility')=='hidden' or ((float(attrs.get('fill-opacity','1'))==0 or attrs.get('fill')=='none') and attrs.get('stroke','none')=='none'): continue
        text=el.text or ''; xs=list(map(float,re.split(r'[\s,]+',el.get('x','0').strip()))); ys=list(map(float,re.split(r'[\s,]+',el.get('y','0').strip())))
        if len(xs)!=len(text) or len(ys) not in (1,len(text)): raise ValueError('incomplete glyph positions')
        family=attrs.get('font-family','').split(',')[0].strip(' \"\''); direction=P@M[:2,0]; direction/=np.linalg.norm(direction)
        for i,ch in enumerate(text): result.append((ch,family,P@(M@[xs[i],ys[min(i,len(ys)-1)],1])[:2],direction))
    if not result: raise ValueError('no visible glyphs')
    return result


def match(want,trace,tolerance=.08):
    """trace rows = (Unicode, actual GID, family->cmap GIDs, origin, baseline direction)."""
    good=[]; pos=np.array([w[2] for w in want]); n=len(want)
    if n<2: raise ValueError('not enough glyphs to validate geometry')
    for i in range(len(trace)-n+1):
        selected=trace[i:i+n]
        if any((code not in (ord(ch),32,0xfffd) or gid<=0 or maps.get(fam.casefold(),{}).get(ord(ch))!=gid or
                np.linalg.norm(np.asarray(orientation)-direction)>.002)
               for (ch,fam,_,direction),(code,gid,maps,_,orientation) in zip(want,selected)): continue
        offsets=np.array([g[3] for g in selected])-pos
        residual=np.linalg.norm(offsets-offsets.mean(axis=0),axis=1)
        if np.max(residual)<=tolerance: good.append(residual)
    if len(good)!=1: raise ValueError(f'no unique verified glyph sequence/physical scale: {len(good)} matches')
    return good[0]


def pdf_trace(page):
    tables=defaultdict(list)
    for xref,_,_,bf,*_ in page.get_fonts(full=True):
        name=bf.split('+')[-1]
        try:
            with TTFont(io.BytesIO(page.parent.extract_font(xref)[3])) as font:
                cmap={k:font.getGlyphID(v) for k,v in (font.getBestCmap() or {}).items()}
                aliases={font['name'].getDebugName(k) for k in (1,16,4)}
                row={s.casefold():cmap for s in aliases if s}
                for identifier in {name,font['name'].getDebugName(6),font['name'].getDebugName(4)} - {None}:
                    tables[identifier.split('+')[-1]].append((xref,row))
        except Exception: tables[name].append((xref,{}))
    result=[]
    for span in page.get_texttrace():
        if span['type']==3 or span['opacity']==0: continue
        t=dict(tables[span['font'].split('+')[-1]]); maps=next(iter(t.values())) if len(t)==1 else {}
        result.extend((c[0],c[1],maps,c[2],span['dir']) for c in span['chars'])
    return result


def main(docx,media,pno,pdfs):
    if not pdfs or int(pno)<1: raise ValueError('need PDF(s) and a positive page number')
    with zipfile.ZipFile(docx) as z:
        ext,warn=svg_extents(z); part='word/media/'+media
        if warn or part not in ext: raise ValueError(f'unresolved drawing extent: {warn}')
        expect=wanted(z.read(part),ext[part])
    bad=False
    for path in pdfs:
        try:
            with pymupdf.open(path) as doc: residual=match(expect,pdf_trace(doc[int(pno)-1]))
            print(f'{path}: {len(expect)} verified visible glyphs, residual median/max {np.median(residual):.3f}/{max(residual):.3f} pt')
        except (ValueError,IndexError) as exc: print(path,'CHECK / UNVERIFIED:',exc); bad=True
    return int(bad)


if __name__=='__main__':
    raise SystemExit(main(sys.argv[1],sys.argv[2],sys.argv[3],sys.argv[4:]))
