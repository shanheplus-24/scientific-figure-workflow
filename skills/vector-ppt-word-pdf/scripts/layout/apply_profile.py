"""Apply profile geometry and type to explicitly identified native plots; never infer data semantics.
Usage: python apply_profile.py INPUT.pptx PLAN.json NEW.pptx [--profile default]
Plan: {"source_sha256":"...", "panels":[{"slide":1,"frame":"10","size_class":"standard",
"origin_cm":[1,1],"members":{"11":"data","12":"axis","13":"legend","14":"legend_line",
"15":"tick_major","16":"tick_label","17":"bar"},"bar_rows":[["17","18","19"]]}]}.
Panels with fig1_sizes also require figure_kind=main, extended, or figure1. Figure 1 with its bespoke
size schedule is refused rather than silently restyled; extended selects text_pt_ed automatically.
frame must be a rectangular outline; members are explicit leaf IDs; bar_rows opts into equal-width,
evenly spaced bars (gap = profile fraction of centre spacing). Set text_table=text_pt_ed for ED.
Panel sizes are read from the profile for one, two and three columns; two-column rows use the first two
columns of the three-column grid. available_width_cm (physical width of ONE data frame, height at the
profile ratio) enlarges a two-column panel only when the user asked for it. origin_cm defaults
to old frame origin. Tick lengths keep the endpoint at the frame; labels keep physical box dimensions.
Page width changes only when all slides are represented. Non-member objects are not modified. The
report distinguishes geometric/structural checks from visual checks. No Office renderer is invoked.
"""
import argparse
import collections
import json
import math
import sys
from pathlib import Path
from lxml import etree
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from layout import layout_core as lc
from recolour.apply_mapping import require
from house_profile import load_profile


def points(item):
    return [p for pts,_,_,_ in item.paths() for p in pts]


def rectangle_frame(item):
    if not item.ext or item.has_text(): return False
    if item.geom_kind()=='prst:rect': return True
    if item.geom_kind()!='cust': return False
    sub=item.paths()
    if len(sub)!=1: return False
    pts,closed,curved,path=sub[0]
    if not closed or curved or len(pts) not in (4,5): return False
    if len(pts)==5:
        if math.dist(pts[0],pts[-1])>1:return False
        pts=pts[:-1]
    corners=item.corners; nearest=[min(range(4),key=lambda i:math.dist(p,corners[i])) for p in pts]
    return (len(set(nearest))==4 and all(math.dist(p,corners[i])<=1 for p,i in zip(pts,nearest))
            and all((j-i)%4 in (1,3) for i,j in zip(nearest,nearest[1:]+nearest[:1])))


def signatures(item):
    return [etree.tostring(e,method='c14n',exclusive=True) for e in item.el.xpath('./p:spPr/a:custGeom|./p:spPr/a:prstGeom|.//a:t',namespaces=lc.NS)]


def box(item, b):
    require(lc.set_box(item,*b), f'unverified rotated box for {item.label()}')


def text_style(item,role,prof,table):
    fig=prof['figure']; sizes=fig[table]; key='tick' if role=='tick_label' else role
    require(key in sizes and item.has_text(),'role does not match shape text or size table')
    require(item.el.find('.//p:ph',lc.NS) is None,'placeholder text inheritance unverified')
    body=item.el.find('p:txBody',lc.NS); require(body is not None,'table text styling unverified')
    pars=lc.paragraphs(body,item.theme,lc.body_props(body)['font_scale']); size=sizes[key]; faces=prof['fonts']
    if size is not None:
        lc.set_autofit(body)
    for p in pars:
        for r in p.runs:
            rp=lc.ensure_rpr(r.el); face=r.face
            if face in (faces['math'],'Symbol','Wingdings') or rp.find('a:sym',lc.NS) is not None and rp.find('a:sym',lc.NS).get('typeface') not in faces['allowed']:
                raise ValueError('math/symbol run requires separate font coverage review')
            if size is not None: rp.set('sz',str(round(100*size)))
            semi=role in ('panel_label','section_title','panel_title','figure_title') or r.bold or face==faces['semibold']
            lc.set_faces(rp,faces['semibold'] if semi else faces['text']); rp.set('b','0')
        end=p.el.find('a:endParaRPr',lc.NS)
        if end is not None and size is not None: end.set('sz',str(round(100*size)))
    if role=='panel_label': require(len(item.text().strip())==1 and item.text().strip() in 'abcdefghijklmnopqrstuvwxyz','unverified panel identifier; refusing to relabel')


def apply(src, plan, dest, profile_name, rules=None):
    from profile_check import require_default_rules
    compared=require_default_rules(rules)
    require(set(plan)=={'source_sha256','panels'} and plan['source_sha256']==lc.sha256(src), 'stale source or invalid plan')
    prof=load_profile(profile_name); fig=prof['figure']; d=lc.Deck(src)
    slides={n:(p,r) for n,p,r in d.slides()}; maps={}; occupied=set(); report=[]; seen={}; max_error=0
    def get(n,k):
        k=str(k); require((n,k) not in occupied and k in maps[n],f'unknown or reused shape s{n}#{k}'); occupied.add((n,k)); return maps[n][k]
    require(plan['panels'],'zero panels')
    for spec in plan['panels']:
        require(not set(spec)-{'slide','frame','size_class','origin_cm','members','bar_rows','text_table','columns','available_width_cm','figure_kind'}, 'unknown layout option')
        family=spec.get('figure_kind')
        require(family in ('main','extended','figure1') or (family is None and not fig.get('fig1_sizes')), 'project needs an explicit figure_kind')
        require(not (family=='figure1' and fig.get('fig1_sizes')), 'figure 1 custom size schedule unverified')
        n=spec['slide']; part,root=slides[n]
        if n not in maps:
            items=lc.walk(root,d.theme_of(part)); maps[n]={s.id:s for s in items}
            require(len(items)==len(maps[n]) and None not in maps[n],'ambiguous/missing shape ids')
        frame=get(n,spec['frame']); require(rectangle_frame(frame), 'require explicit rectangular frame')
        src_box=frame.bbox; x,y,X,Y=src_box; w=X-x; h=Y-y; require(w>0 and h>0,'degenerate frame')
        W,H=fig['plot_area_cm'][spec.get('size_class','standard')]; cols=spec.get('columns',1)
        require(type(cols) is int and 1<=cols<=fig['layout']['max_columns'],'invalid number of panel columns')
        if cols==2 and 'available_width_cm' in spec:
            width=spec['available_width_cm']; require(0<width<=fig['layout']['slide_width_cm']/2,'invalid column width')
            H=width*H/W; W=width
        else: require('available_width_cm' not in spec,'explicit width only accepted for two columns')
        W*=lc.EMU_CM; H*=lc.EMU_CM
        dx,dy=(v*lc.EMU_CM for v in spec['origin_cm']) if 'origin_cm' in spec else (x,y)
        require(all(math.isfinite(v) for v in (dx,dy,W,H)) and 0<=dx and dx+W<=fig['layout']['slide_width_cm']*lc.EMU_CM+1 and 0<=dy and dy+H<=d.slide_h+1,'target plot frame outside page')
        transform=lambda a,b:(dx+(a-x)*W/w,dy+(b-y)*H/h)
        members=spec['members']; require(isinstance(members,dict) and members,'empty member map')
        sel={str(k):(get(n,k),role) for k,role in members.items()}
        require(all(isinstance(role,str) for i,role in sel.values()),'unrecognised role')
        # Preflight / snapshot geometry before modifying any XML in this panel.
        series={}; original={}; sig={}; norm_geom=0
        for i,role in [(frame,'frame'),*sel.values()]:
            require(i.xf is not None and i.tag in ('sp','cxnSp'), f'unverified shape transform: {i.label()}')
            if role in ('frame','axis','data','whisker','bar','legend_line','tick_major','tick_minor'):
                require(i.T_parent.axis_aligned() and not i.rot, f'unverified rotated data transform: {i.label()}')
            require(i.el.find('.//p:ph',lc.NS) is None and i.el.find('.//a:stCxn',lc.NS) is None and i.el.find('.//a:endCxn',lc.NS) is None,'placeholder or attached connector geometry unverified')
            if role in ('frame','tick_major','tick_minor','axis','whisker'):
                stroke=i.line()
                if stroke['el'] is not None or i.el.find('p:style/a:lnRef',lc.NS) is not None:
                    require(stroke.get('opacity_verified',False) and stroke['visible'] is True and stroke.get('alpha') in (None,1.0) and stroke.get('kind')=='solidFill', f'{i.label()}: transparent or unverified stroke; refusing to replace')
            original[i.id]=i.bbox; sig[i.id]=signatures(i)
            if role in ('axis','data','whisker'):
                require(i.geom_kind() in ('cust','prst:line','prst:straightConnector1','prst:rect','prst:ellipse'),'unverified data path type')
                series[i.id]=points(i); require(series[i.id], 'empty data geometry')
                for path in i.el.findall('.//a:custGeom/a:pathLst/a:path',lc.NS):
                    require(int(path.get('w',0))>0 and int(path.get('h',0))>0,'implicit or degenerate path viewport unverified')
        expected='text_pt_ed' if family=='extended' and 'text_pt_ed' in fig else 'text_pt'
        table=spec.get('text_table',expected); require(table in ('text_pt','text_pt_ed') and table in fig and (family is None or table==expected),'incompatible text size table')
        box(frame,(dx,dy,dx+W,dy+H)); lc.set_solid_line(frame,fig['line_pt']['axis']*lc.EMU_PT,prof['colour']['black'])
        if fig['background']=='transparent':
            for brush in frame.sppr.xpath('./a:noFill|./a:solidFill|./a:gradFill|./a:grpFill|./a:pattFill|./a:blipFill',namespaces=lc.NS):
                frame.sppr.remove(brush)
            lc.insert_ordered(frame.sppr,etree.Element(lc.A+'noFill'),lc.SPPR_ORDER)
        for k,(i,role) in sel.items():
            l,t,r,b=original[k]; l2,t2=transform(l,t); r2,b2=transform(r,b); cx,cy=(l+r)/2,(t+b)/2
            if role in ('axis','data','whisker','bar'):
                require(not i.has_text(),'data shape contains text'); box(i,(l2,t2,r2,b2))
                if role=='bar': require(i.geom_kind()=='prst:rect','bar shape must be rectangular')
                width=fig['line_pt'][{'bar':'bar_outline'}.get(role,role)]*lc.EMU_PT
                if role in ('axis','whisker'):
                    lc.set_solid_line(i,width,prof['colour']['black'])
                else:
                    stroke=i.line()
                    if role=='data': require(stroke['visible'] is True, 'data stroke absent, transparent or unresolved')
                    if stroke['visible'] is None: raise ValueError(f'{i.label()}: unresolved outline')
                    if stroke['visible']: lc.set_line_width(i,width)
            elif role in ('legend_line','tick_major','tick_minor'):
                require(i.geom_kind() in ('prst:line','prst:straightConnector1') and not i.has_text() and ((r==l)!=(b==t)), 'require single horizontal or vertical key/tick')
                horiz=(b==t)
                if role=='legend_line':
                    require(i.line()['visible'] is True,'legend stroke absent, transparent or unresolved')
                    size=fig['legend_key_cm']; length=size*lc.EMU_CM if size is not None else (r-l if horiz else b-t)
                    box(i,(l2,t2,l2+length if horiz else l2,t2 if horiz else t2+length)); lc.set_line_width(i,fig['line_pt']['legend_line']*lc.EMU_PT)
                else:
                    size=fig['tick_len_pt'][role.split('_')[1]]; length=size*lc.EMU_PT if size is not None else (r-l if horiz else b-t)
                    near0=min(abs(l-x),abs(l-X)) if horiz else min(abs(t-y),abs(t-Y)); near1=min(abs(r-x),abs(r-X)) if horiz else min(abs(b-y),abs(b-Y))
                    require(min(near0,near1)<=3 and near0!=near1,'tick does not have an unambiguous frame endpoint')
                    if near0<near1: box(i,(l2,t2,l2+length if horiz else l2,t2 if horiz else t2+length))
                    else: box(i,(r2-length if horiz else r2,b2 if horiz else b2-length,r2,b2))
                    lc.set_solid_line(i,fig['line_pt']['tick']*lc.EMU_PT,prof['colour']['black'])
            elif role=='keep': pass
            else:
                text_style(i,role,prof,table); u,v=transform(cx,cy); lc.move(i,u-cx,v-cy)
        bar_ids=set()
        for ids in spec.get('bar_rows',[]):
            ids=list(map(str,ids)); require(len(ids)>1 and len(set(ids))==len(ids) and not bar_ids.intersection(ids) and all(k in sel and sel[k][1]=='bar' for k in ids),'invalid bar row')
            bar_ids.update(ids); centres=[sel[k][0].centre[0] for k in ids]; step=(centres[-1]-centres[0])/(len(ids)-1)
            require(step>0 and all(abs(b-a-step)<3 for a,b in zip(centres,centres[1:])), 'nonuniform bar grid')
            gap=prof['colour']['bar_gap_fraction']; require(0<=gap<1,'invalid bar gap'); hw=step*(1-gap)/2
            for k,c in zip(ids,centres):
                i=sel[k][0]; l,t,r,b=i.bbox; require(dx-2<=c-hw and c+hw<=dx+W+2,'bar outside frame'); box(i,(c-hw,t,c+hw,b))
        for i,role in [(frame,'frame'),*sel.values()]:
            require(signatures(i)==sig[i.id],f'path commands or text content changed: {i.id}')
            if i.id in series:
                now=points(i); require(len(now)==len(series[i.id]),'path vertex count changed')
                for a,b in zip(series[i.id],now):
                    expected=transform(*a); err=math.dist(expected,b); require(err<=3, f'non-affine data move on {i.id}: {err} EMU'); max_error=max(max_error,err); norm_geom+=1
            if role=='bar':
                l,t,r,b=original[i.id]; expected_top=transform((l+r)/2,t); expected_bottom=transform((l+r)/2,b)
                l,t,r,b=i.bbox
                for expected,actual in ((expected_top,((l+r)/2,t)),(expected_bottom,((l+r)/2,b))):
                    err=math.dist(expected,actual);require(err<=3, f'bar centre or value endpoint changed: {i.id}');max_error=max(max_error,err)
            if i.bbox and role!='keep':
                l,t,r,b=i.bbox; require(-3<=l<=r<=fig['layout']['slide_width_cm']*lc.EMU_CM+3 and -3<=t<=b<=d.slide_h+3, f'object outside target page: {i.id}')
        report.append(dict(slide=n,frame=frame.id,frame_cm=[W/lc.EMU_CM,H/lc.EMU_CM],members=len(sel),normalized_points_checked=norm_geom,bar_gap_rows=len(spec.get('bar_rows',[]))))
        d.touch(part)
    width=round(fig['layout']['slide_width_cm']*lc.EMU_CM)
    if d.slide_w!=width:
        require(set(maps)==slides.keys() and all((n,k) in occupied for n,m in maps.items() for k in m), 'page-width change requires a plan covering every leaf on every slide')
        d.set_slide_size(cx=width)
    d.save(dest)
    unassigned={n:sorted(k for k in items if (n,k) not in occupied) for n,items in maps.items()}
    return dict(status='scoped_layout_applied',global_rule_checks=compared,unassigned_shape_ids=unassigned,panels=report,max_point_error_emu=max_error,unverified=['PowerPoint render, font coverage, ink collisions and label padding','axis-range semantics, data ownership and undeclared shapes','multi-panel spacing/columns outside approved frame locations'])


if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('source'); ap.add_argument('plan'); ap.add_argument('output'); ap.add_argument('--profile',default='default'); ap.add_argument('--rules',nargs='+'); a=ap.parse_args()
    try: print(json.dumps(apply(a.source,json.loads(Path(a.plan).read_text(encoding='utf-8-sig')),a.output,a.profile,a.rules),indent=2))
    except (ValueError,KeyError,TypeError,OSError) as e: ap.exit(2,f'refused: {e}\n')
