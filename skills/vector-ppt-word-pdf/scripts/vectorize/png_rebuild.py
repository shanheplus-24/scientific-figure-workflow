"""Rebuild measurable PNG regions as native PPT objects. Unresolved pixels remain an image."""
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
import hashlib
import json
import os
from pathlib import Path
import re
import math
import subprocess

import numpy as np
from PIL import Image
from scipy import ndimage as ndi
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Pt
from pptx_package import new_deck
from shapely import LineString
from word_safety import outputs
from house_profile import load_profile


def detect_words(im,work):
    if os.name!='nt':
        return [],'Windows OCR unavailable'
    source=work/'ocr-input.png'
    scale=min(2,3600/max(im.size))
    im.resize(tuple(max(1,round(v*scale)) for v in im.size),Image.Resampling.LANCZOS).save(source)
    try:
        proc=subprocess.run(['powershell.exe','-NoProfile','-ExecutionPolicy','Bypass','-File',
            str(Path(__file__).with_name('ocr_windows.ps1')),'-ImagePath',str(source.resolve())],
            stdout=subprocess.PIPE,stderr=subprocess.PIPE,timeout=60,check=True)
        words=json.loads(proc.stdout.decode('utf-8-sig'))
        for row in words: row['box']=[round(v/scale) for v in row['box']]
        return words,'Windows OCR'
    except (ValueError,OSError,subprocess.SubprocessError):
        return [],'OCR unavailable or failed, labels retained in pixels'


def components(mask):
    labels,count=ndi.label(mask,np.ones((3,3),bool))
    if count>15000: return
    for k,sl in enumerate(ndi.find_objects(labels),1):
        if sl is not None:
            yield sl,labels[sl]==k


def axis_regions(dark,vertical):
    a=dark.T if vertical else dark
    size=max(24,a.shape[1]//7)
    lines=ndi.minimum_filter1d(a,size,axis=1,mode='constant')
    lines=ndi.maximum_filter1d(lines,size,axis=1,mode='constant',origin=-1 if size%2==0 else 0)
    for sl,region in components(lines & a):
        h,w=region.shape
        if h<=max(3,w*.033) and region.mean()>.93:
            yield (sl[::-1],region.T) if vertical else (sl,region)


def hexcolor(c):
    return ''.join(f'{int(v):02X}' for v in c)


def analyse(im,work,manual):
    src=np.asarray(im)
    h,w=src.shape[:2]
    rgb=np.array(Image.alpha_composite(Image.new('RGBA',im.size,'white'),im).convert('RGB'))
    lo=rgb.min(2)
    hi=rgb.max(2)
    dark=(hi<118)&(hi-lo<30)
    # Exclude photographic texture and irregular backgrounds before tracing.
    dense=ndi.uniform_filter((lo<235).astype('f'),size=15)>.45
    texture=ndi.uniform_filter(((hi>25)&(lo<234)&(np.abs(ndi.laplace(rgb[:,:,1].astype('f')))>24)).astype('f'),size=19)>.27
    protected=ndi.maximum_filter(texture & dense,size=11)
    used=np.zeros((h,w),bool)
    items=[]
    rejected=[]
    def add(kind,sl,mask,color,**extra):
        y,x=sl
        box=[x.start,y.start,x.stop-x.start,y.stop-y.start]
        items.append(dict(kind=kind,box=box,color=color,**extra))
        used[sl]|=mask

    with ThreadPoolExecutor(max_workers=3) as pool:
        future=pool.submit(detect_words,Image.fromarray(rgb),work) if manual is None else None
        jobs=[pool.submit(lambda v:list(axis_regions(dark & ~protected,v)),v) for v in (True,False)]
        for j in jobs:
            for sl,region in j.result():
                add('line',sl,region,'000000')
        words,engine=future.result() if future else (manual,'reviewed labels')
    merged=[]
    for word in words:
        x,y,a,b=word['box']
        if merged and manual is None:
            last=merged[-1]
            u,v,c,d=last['box']
            if (-1<=x-u-c<.65*max(b,d) and abs(y+b/2-v-d/2)<.28*max(b,d)
                    and last['text'][-1:].isalpha() and word['text'][:1].isalpha()):
                last['text']+=' '+word['text']
                last['box']=[u,min(y,v),x+a-u,max(y+b,v+d)-min(y,v)]
                continue
        merged.append(dict(word))
    for row in merged:
        x,y,bw,bh=row['box']
        if min(x,y)<0 or min(bw,bh)<1 or x+bw>w+1 or y+bh>h+1:
            if manual is not None: raise ValueError('label outside PNG')
            rejected.append(row)
            continue
        t=row['text'].strip()
        sl=(slice(max(0,y-2),min(h,y+bh+2)),slice(max(0,x-2),min(w,x+bw+2)))
        ink=lo[sl]<245
        if (not t or re.search(r'[\u2070-\u209f²³¹]',t) or used[sl].any() or protected[sl].any()
                or not .015<ink.mean()<.58 or (hi[sl]-lo[sl]>42).mean()>.02
                or not dark[sl].any() or (manual is None and not any(c.isalnum() for c in t))):
            rejected.append(row)
            continue
        # A boundary crossing means the box may erase a tick, a curve or neighbouring text.
        if any(edge.mean()>.12 for edge in (ink[0],ink[-1],ink[:,0],ink[:,-1])):
            rejected.append(row)
            continue
        add('text',sl,ink,'000000',text=t,source_box=row['box'])

    # Only trace uniform solid colours. No conversion from pixel coordinates to data values.
    bright=(hi-lo>32)&(src[:,:,3]==255)&~protected&~used
    codes=(rgb[:,:,0].astype('i')<<16)|(rgb[:,:,1].astype('i')<<8)|rgb[:,:,2]
    vals,counts=np.unique(codes[bright],return_counts=True)
    for idx in np.argsort(-counts)[:16]:
        if counts[idx]<24: break
        color=f'{int(vals[idx]):06X}'
        for sl,m in components((codes==vals[idx]) & bright):
            a,b=m.shape
            if m.sum()<24 or len(items)>1200: continue
            if m.mean()>.965 and min(a,b)>=4:
                add('rect',sl,m,color)
            elif min(a,b)>=6 and .83<a/b<1.2 and .64<m.mean()<.87:
                yy,xx=np.ogrid[:a,:b]
                ellipse=((xx+.5-b/2)/(b/2))**2+((yy+.5-a/2)/(a/2))**2<=1
                if np.mean(ellipse!=m)<.09: add('marker',sl,m,color)
            elif b>=max(30,w*.045) and m.mean()<.54 and m.sum()/b<max(12,h*.035):
                # Reject loops, shared x coordinates and branched components.
                y0=np.argmax(m,axis=0)
                y1=a-1-np.argmax(m[::-1],axis=0)
                if not np.all(m.sum(0)==y1-y0+1) or (y1-y0).max()>max(20,h*.06): continue
                points=LineString(list(enumerate((y0+y1)/2))).simplify(.6)
                add('curve',sl,m,color,points=list(points.coords))
            elif b>=max(30,w*.045) and a<=max(3,h*.01) and m.all():
                add('curve',sl,m,color,points=[(0,a/2),(b-1,a/2)])
    # Short ticks must touch the axis and be thin. Avoid tracing arbitrary text strokes.
    lines=[r['box'] for r in items if r['kind']=='line']
    for sl,m in components(dark & ~used & ~protected):
        y,x=sl
        a,b=m.shape
        if min(a,b)>max(5,min(h,w)*.012) or max(a,b)<4 or max(a,b)>min(w,h)*.075 or m.mean()<.9: continue
        for u,v,c,d in lines:
            if (d>c and b>=2*a and v<=y.start<v+d and min(abs(x.stop-u),abs(x.start-u-c))<3 or
                c>d and a>=2*b and u<=x.start<u+c and min(abs(y.stop-v),abs(y.start-v-d))<3):
                add('tick',sl,m,'000000')
                break
    remain=src.copy()
    edge=ndi.binary_dilation(used)&~used&~protected
    # Only remove thin antialias fringes, never a whole text or shape bounding box.
    remain[used | (edge & (lo>145) & (lo<255)),3]=0
    white=(lo==255)&(src[:,:,3]==255)
    outside=ndi.binary_propagation(np.pad(np.zeros((h-2,w-2),bool),1,constant_values=True)&white,mask=white)
    remain[outside & ~protected,3]=0
    if protected.mean()>.42 or len(items)>1200:
        items=[]
        rejected=merged
        engine+=' (dense image kept intact)'
    if not items: remain=src.copy()
    return items,Image.fromarray(remain),engine,rejected


def bounds_for_frame(im):
    # Avoid stretching unidentified photographic or dense image regions.
    return np.count_nonzero(np.asarray(im.getchannel('A')))/max(1,im.width*im.height)>.10


def convert(source,dst,work,labels=None,profile='default'):
    source=Path(source)
    digest=hashlib.sha256(source.read_bytes()).hexdigest()
    manual=None
    if labels:
        user=json.loads(Path(labels).read_text(encoding='utf-8-sig'))
        if user['sha256']!=digest: raise ValueError('label list belongs to another image')
        manual=user['labels']
    with Image.open(source) as im:
        if im.format!='PNG' or im.n_frames!=1 or min(im.size)<3 or im.width*im.height>24000000:
            raise ValueError('expected one 3+ pixel PNG, up to 24 megapixels')
        rgba=im.convert('RGBA')
        dpi=im.info.get('dpi',(96,96))[0]
        icc=im.info.get('icc_profile')
    items,remaining,engine,rejected=analyse(rgba,work,manual)
    style=load_profile(profile)
    fig=style['figure']
    page=round(fig['layout']['slide_width_cm']*360000)
    w,h=rgba.size
    sx=sy=min((page-144000)/w,914400/max(1,dpi))
    vertical=[r['box'] for r in items if r['kind']=='line' and r['box'][3]>h*.4]
    horizontal=[r['box'] for r in items if r['kind']=='line' and r['box'][2]>w*.4]
    frame=False
    if len(vertical)==len(horizontal)==1 and (not bounds_for_frame(remaining)):
        x,y,aw,ah=vertical[0]
        u,v,bw,bh=horizontal[0]
        if abs(x-u)<max(aw*2,w*.03) and abs(y+ah-v)<max(bh*2,h*.03):
            fw,fh=fig['plot_area_cm']['standard']
            sx,sy=fw*360000/bw,fh*360000/ah
            frame=True
    ox,oy=72000,85000
    if w*sx+2*ox>page+1 or h*sy+2*oy>51206400: raise ValueError('manual layout required')
    seed=BytesIO()
    new_deck(page,round(h*sy+2*oy)).save(seed)
    seed.seek(0)
    deck=Presentation(seed)
    shapes=deck.slides[0].shapes
    bounds=remaining.getchannel('A').getbbox()
    if not bounds and not items: raise ValueError("empty transparent PNG")
    if bounds:
        stream=BytesIO()
        if not items:
            stream.write(source.read_bytes())
            bounds=(0,0,w,h)
        else:
            remaining.crop(bounds).save(stream,'PNG',icc_profile=icc)
        x,y,right,bottom=bounds
        shapes.add_picture(stream,round(ox+x*sx),round(oy+y*sy),round((right-x)*sx),round((bottom-y)*sy)).name='Raster detail'
    for i,item in enumerate(items):
        x,y,a,b=item['box']
        x,y,dx,dy=round(ox+x*sx),round(oy+y*sy),round(a*sx),round(b*sy)
        kind=item['kind']
        color=RGBColor.from_string(item['color'])
        if kind=='text':
            size=fig['text_pt']['default']
            height=round(Pt(size*1.45))
            width=min(page,max(dx,round(Pt(size*.6*len(item['text'])))))
            left=max(0,min(page-width,x+(dx-width)//2))
            shape=shapes.add_textbox(left,max(0,y+(dy-height)//2),width,height)
            tf=shape.text_frame
            tf.auto_size=MSO_AUTO_SIZE.NONE
            tf.word_wrap=False
            tf.margin_top=tf.margin_bottom=tf.margin_left=tf.margin_right=0
            tf.vertical_anchor=MSO_ANCHOR.MIDDLE
            p=tf.paragraphs[0]
            p.alignment=PP_ALIGN.CENTER
            r=p.add_run()
            r.text=item['text']
            r.font.size=Pt(size)
            r.font.name=style['fonts']['text']
            r.font.color.rgb=color
        elif kind in ('rect','marker'):
            if kind=='marker':
                diameter=round(math.sqrt(dx*dy))
                x+=(dx-diameter)//2
                y+=(dy-diameter)//2
                dx=dy=diameter
            shape=shapes.add_shape(MSO_SHAPE.RECTANGLE if kind=='rect' else MSO_SHAPE.OVAL,x,y,dx,dy)
            shape.fill.solid()
            shape.fill.fore_color.rgb=color
            shape.line.fill.background()
        else:
            if kind=='curve':
                points=[(round(x+(a+.5)*sx),round(y+(b+.5)*sy)) for a,b in item['points']]
                line=shapes.build_freeform(*points[0])
                line.add_line_segments(points[1:],close=False)
                shape=line.convert_to_shape()
                shape.fill.background()
            else:
                if kind=='tick':
                    length=round(Pt(fig['tick_len_pt']['major']))
                    if a>b:
                        if vertical and item['box'][0]<vertical[0][0]: x+=dx-length
                        dx=length
                    else:
                        if horizontal and item['box'][1]<horizontal[0][1]: y+=dy-length
                        dy=length
                coords=(x,y+dy//2,x+dx,y+dy//2) if a>b else (x+dx//2,y,x+dx//2,y+dy)
                shape=shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*coords)
            shape.line.color.rgb=color
            shape.line.width=Pt(fig['line_pt']['data' if kind=='curve' else 'axis'])
        shape.name=f'{kind} {i+1}'
    report={'sha256':digest,'source_px':[w,h],'ocr':engine,'frame_mapped':frame,
            'counts':dict(Counter(i['kind'] for i in items)),'residual_px':bounds,
            'labels':[{'text':i['text'],'box':i['source_box']} for i in items if i['kind']=='text'],
            'rejected':rejected,'objects':items,'review':['Check OCR, tick values and colours against source.',
            'Pixel traces are approximate. No source data inferred.'] if items else ['Raster only. No native shape detected.']}
    with outputs([dst,work/'png-plan.json']) as (ppt,log):
        deck.save(ppt)
        if len(Presentation(ppt).slides[0].shapes)!=len(items)+bool(bounds): raise ValueError('shape count mismatch')
        log.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
    return report
