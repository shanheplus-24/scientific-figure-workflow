"""Apply an approved scan_colours mapping to a NEW file. Scope: explicit native colours and
explicitly identified, single-owner indexed scientific PNGs (not photographs). This is not a
whole-deck conformance gate. JSON evidence is printed to stdout; refusal never publishes a deck.
PNG recipe in rasters: {part, slide, id, kind:'indexed_classes', entries:{'0':{'palette':1},...}}.
The original PNG samples, order, transparency, coordinates and all non-PLTE chunks stay byte-identical.
For a known indexed scalar heatmap use kind='indexed_scalar', entries mapping every used PNG
index to its *reviewed low-to-high scalar coordinate in [0,1]*. Colours use profile raster PCHIP;
unknown/inverted scales must not be inferred from the old pixel colours.
Usage: python apply_mapping.py source.pptx approved.json output.pptx
"""
import argparse
import collections
import hashlib
import io
import json
import struct
import sys
import zlib
from contextlib import closing
from pathlib import Path
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from house_profile import load_profile
from recolour import palette as pl
from recolour.deck import (Deck, A, P, R, NS, cnv, deck_parts, colour_uses, load_exceptions, excepted,
                           set_colour, drop_alpha, COLOUR_QN)


def require(ok, msg):
    if not ok:
        raise ValueError(msg)


def pick(seq, i):
    require(type(i) is int and 1 <= i <= len(seq), f'invalid 1-based index {i}')
    return seq[i-1]


def target(spec, old, profile, role):
    if spec == 'keep':
        return old
    if spec in ('black', 'white'):
        return {'black':'000000','white':'FFFFFF'}[spec]
    require(isinstance(spec,dict) and len(spec)==1, f'unresolved or unsupported target {spec!r}')
    k,v = next(iter(spec.items()))
    if k == 'palette': return pick(pl.palette_of(profile), v)
    if k == 'pair': return pick(pl.pair_colours(profile), v)
    if k in ('series','bar'):
        require(isinstance(v,list) and len(v)==2 and type(v[1]) is int and v[1]>0,'expected [index,count]')
        if k=='bar': require(role=='fill','bar mapping requires a reviewed bar fill')
        return pick((pl.series_colours if k=='series' else pl.bar_colours)(profile,v[1]),v[0])
    if k=='tint':
        require(role in ('fill','background','grad'),'tint is a fill decision')
        return pl.tint(pick(pl.palette_of(profile),v), profile['colour']['tint_fraction'])
    raise ValueError(f'unsupported target {k}')


def bound_exceptions(profile, bindings, owners):
    excs, free = load_exceptions(profile)
    require(not free, f'unverified free-text exceptions: {free}')
    require(set(bindings)=={e['binding'] for e in excs if e.get('binding')}, 'exception bindings disagree with profile')
    out=[]
    for e in excs:
        key=e.get('binding')
        if key:
            b=bindings[key]
            if b=={'absent':True}: continue
            require(isinstance(b,dict) and type(b.get('slide')) is int and b['slide'] in owners, f'unbound exception: {key}')
            ids=b.get('ids')
            require(set(b)==({'slide','ids'} if e['scope']=='shapes' else {'slide'}), f'invalid binding scope {key}')
            if e['scope']=='shapes':
                require(isinstance(ids,list) and ids and all(str(i) in owners[b['slide']] for i in ids), f'unknown ids in {key}')
            e.update(bound=True,slide=[b['slide']],id=[str(i) for i in ids] if ids else None)
        out.append(e)
    return out


def geometry_digest(root):
    """Shape coordinates, native paths and chart values/coordinates must be identical before and after."""
    nodes=root.xpath('.//a:xfrm|.//p:xfrm|.//a:custGeom|.//a:prstGeom|.//c:v|.//c:f|.//a:t',namespaces=NS)
    return hashlib.sha256(b''.join(etree.tostring(n,method='c14n',exclusive=True) for n in nodes)).hexdigest()


def indexed_png(raw, entries, prof, kind='indexed_classes'):
    from PIL import Image
    with Image.open(io.BytesIO(raw)) as im:
        require(im.format=='PNG' and im.mode=='P' and getattr(im,'n_frames',1)==1, 'only single-frame indexed PNG is supported')
        indices=im.tobytes(); used=set(indices)
    require({str(i) for i in used}==set(entries), 'need an explicit decision for every used PNG index')
    require(kind in ('indexed_classes','indexed_scalar'), 'unknown indexed PNG semantics')
    if kind=='indexed_scalar':
        from scipy.interpolate import PchipInterpolator
        import numpy as np
        vals=[entries[str(i)] for i in sorted(used)]
        require(all(type(v) in (float,int) and 0<=v<=1 for v in vals),'invalid scalar coordinates')
        nodes=[pl.h2rgb(h) for h in pl.palette_of(prof,True)]
        colour_by_index=dict(zip(sorted(used),map(pl.rgb2h,PchipInterpolator(np.linspace(0,1,len(nodes)),nodes)(vals))))
    out=bytearray(raw); pos=8; seen=False
    while pos<len(raw):
        n=struct.unpack('>I',raw[pos:pos+4])[0]; tag=raw[pos+4:pos+8]; data=bytearray(raw[pos+8:pos+8+n]); end=pos+12+n
        require(end<=len(raw) and (zlib.crc32(tag+data)&0xffffffff)==int.from_bytes(raw[end-4:end],'big'), 'invalid PNG chunk')
        require(tag not in (b'iCCP',b'acTL',b'cICP') and (tag!=b'gAMA' or int.from_bytes(data,'big')==45455), 'unknown PNG colour interpretation')
        if tag==b'PLTE':
            require(not seen,'duplicate PLTE'); seen=True
            for i in used:
                old=data[3*i:3*i+3].hex().upper(); require(len(old)==6,'PNG has absent palette entry')
                hx=colour_by_index[i] if kind=='indexed_scalar' else target(entries[str(i)],old,prof,'raster')
                data[3*i:3*i+3]=bytes.fromhex(hx)
            require(len({bytes(data[3*i:3*i+3]) for i in used})==len(used),'output merges class colours')
            out[pos+8:end]=data+struct.pack('>I',zlib.crc32(tag+data)&0xffffffff)
        pos=end
    require(seen,'missing PNG palette')
    with Image.open(io.BytesIO(out)) as im: require(im.tobytes()==indices,'PNG index plane changed')
    return bytes(out),hashlib.sha256(indices).hexdigest()


def apply(src, plan, dest, rules_paths=None):
    from profile_check import require_default_rules
    compared=require_default_rules(rules_paths)
    require(plan.get('approved') is True, 'approve the reviewed mapping before applying')
    require(not (set(plan)-{'_how','approved','profile','source_sha256','profile_sha256','slides','colours','rules','bindings','rasters'}),'unknown mapping option')
    require(hashlib.sha256(Path(src).read_bytes()).hexdigest()==plan['source_sha256'],'stale source deck')
    prof=load_profile(plan['profile'])
    require(hashlib.sha256(json.dumps(prof,sort_keys=True).encode()).hexdigest()==plan['profile_sha256'],'stale profile')
    with closing(Deck(src)) as d:
        slides=dict(d.slides()); sel=set(plan['slides'])
        require(sel and sel<=slides.keys(), 'empty or invalid slide selection')
        owners={n:{cnv(s)[0] for s in d.xml(p).iter(P+'sp',P+'grpSp',P+'cxnSp',P+'pic',P+'graphicFrame')} for n,p in slides.items()}
        excs=bound_exceptions(prof, plan['bindings'], owners)
        rules={}; used=set(); path_evidence={}; checks=0; edits=0; raster_checks={}; review=[]
        for rule in plan['rules']:
            keys=('slide','part','id','role','hex')
            require(set(rule)==set(keys)|{'to'},'unknown or incomplete scoped selector')
            key=tuple(rule[k] for k in keys); require(key not in rules,'duplicate scoped rule'); rules[key]=rule['to']
        allowed={'to','suggest','class','L','C','h','nearest','uses','slides','note'}
        for code, item in plan['colours'].items():
            require(isinstance(item,dict) and 'to' in item and not set(item)-allowed, f'unsupported colour decision for {code}')
        encountered=set()
        parts=deck_parts(d,sel)
        chart_count=collections.Counter(p for _,p,h in deck_parts(d) if p!=h)
        for n,p,h in parts:
            root=d.xml(p); before=geometry_digest(root)
            refs=(p!=h and (any(r['Type'].endswith('/themeOverride') for r in d.rels(p)) or root.find('c:clrMapOvr',NS) is not None))
            for u in colour_uses(d,n,p,{},h):
                checks+=1; sid=u.chain[0][1] if u.chain else None; key=(n,p,sid,u.role,u.hex)
                encountered.add(u.hex)
                if key in rules: used.add(key); spec=rules[key]
                else: spec=plan['colours'].get(u.hex,{}).get('to')
                require(u.hex is not None and spec is not None, f'{u.describe()}: unresolved colour or mapping')
                require(not refs or not u.src.startswith('schemeClr'), 'unresolved chart-local colour override')
                dst=target(spec,u.hex,prof,u.role)
                if dst==pl.grey_of(prof):
                    require(key in rules and isinstance(spec,dict) and 'bar' in spec, 'grey needs a scoped bar decision')
                chain=u.chain if p==h else []
                if u.role in ('grad','lgrad','text-grad') and excepted(excs,n,chain,'gradient',u.role):
                    require(dst==u.hex, f'{u.describe()}: profile protects this gradient')
                a=excepted(excs,n,chain,'alpha',u.role)
                opacity=a.get('opacity',u.alpha) if a else (None if prof['colour']['opaque'] else u.alpha)
                if u.alpha==0 and opacity!=0: raise ValueError(f'{u.describe()}: refusing to reveal invisible geometry')
                if dst==u.hex and opacity==u.alpha: continue
                require(not u.approx and not u.role.startswith('style-') and u.role not in ('effect','blip'), f'{u.describe()}: inherited/approximate/effect edit is unverified')
                require(p==h or chart_count[p]==1, 'shared chart cannot be edited in place')
                if dst!=u.hex:
                    set_colour(u.el,dst,opacity)
                else:
                    drop_alpha(u.el)
                    if opacity is not None: etree.SubElement(u.el,A+'alpha',val=str(round(opacity*100000)))
                edits+=1; d.touch(p)
            after=geometry_digest(root); require(before==after,'geometry or chart values changed'); path_evidence[p]=before
        require(encountered==plan['colours'].keys(), 'mapping colour inventory differs from selected parts')
        require(used==rules.keys(),'unmatched scoped rules')
        for r in plan.get('rasters',[]):
            require(set(r)=={'part','slide','id','kind','entries'} and r['kind'] in ('indexed_classes','indexed_scalar') and r['slide'] in sel,'unsupported raster scope')
            p=r['part']; require(p not in raster_checks and p.startswith('ppt/media/'),'duplicate or invalid raster')
            hosts=[(n,b) for n,s in slides.items() for b in d.xml(s).iter(A+'blip') if d.rel_target(s,b.get(R+'embed'))==p]
            refs=[q for q in d.order if q.endswith('.rels') for rel in d.xml(q) if (rel.get('Target') or '').split('/')[-1]==p.split('/')[-1]]
            require(len(refs)==len(hosts)==1,'shared or unverified bitmap owner')
            n,b=hosts[0]; pic=next((e for e in b.iterancestors() if e.tag==P+'pic'),None)
            require(n==r['slide'] and pic is not None and cnv(pic)[0]==str(r['id']) and not len(b), 'incorrect bitmap owner or adjusted blip')
            data,hash_=indexed_png(d.read(p),r['entries'],prof,r['kind']); d.put(p,data); raster_checks[p]=hash_
        require(checks or raster_checks,'zero colours or bitmap samples checked')
        for n,p in slides.items():
            if n in sel:
                review += [{'slide':n,'shape':cnv(s)[0],'feature':'bitmap pixels not recoloured'} for s in d.xml(p).iter(P+'pic') if not any(r['slide']==n and str(r['id'])==cnv(s)[0] for r in plan['rasters'])]
        d.save(dest,touch_modified=False)
    return dict(status='scoped_mapping_applied', global_rule_checks=compared, explicit_uses=checks, edits=edits, geometry_sha256_before_equals_after=path_evidence, unchanged_raster_indices=raster_checks, review=review, unverified=['master/layout and theme style appearance','semantic mapping beyond approved decisions','PowerPoint rendering and collisions'])


if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('source'); ap.add_argument('mapping'); ap.add_argument('output'); ap.add_argument('--rules',nargs='+'); a=ap.parse_args()
    try: print(json.dumps(apply(a.source,json.loads(Path(a.mapping).read_text(encoding='utf-8-sig')),a.output,a.rules),indent=2))
    except (KeyError,ValueError,OSError,TypeError) as e: ap.exit(2,f'refused: {e}\n')
