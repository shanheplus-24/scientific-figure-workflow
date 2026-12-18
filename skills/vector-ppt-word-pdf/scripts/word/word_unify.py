"""Format explicit roles in a NEW DOCX. The direct CLI is single-section. Use auto_process.py for adaptive layout.
--roles: JSON array (main story only), or {part_name:[roles in XML paragraph order]} covering every story.
Roles: body, title, doc_label, authors, affiliations, heading1, si_notes_heading, si_references_heading,
subheading, caption, inline_math, figure, table, list, references, toc, header, footer, page_number.
Existing fields, pictures, equations, numbering definitions and revision histories are not regenerated.
Links plain single-run DOI/URLs in explicit references. No text edits, label generation, inferred roles or rendered-layout certification.
"""
import argparse
import copy
import json
import re
import sys
from pathlib import Path
from lxml import etree as E
from wordcommon import W,M,R,CT,PKG_REL,q,load_profile,scan_fields
from word_safety import Docx,check,dump,outputs,resolve,rel_part
from docx_text_compare import events

class Refusal(ValueError): pass

def require(ok,why):
    if not ok: raise Refusal(why)


def name(e): return E.QName(e).localname

def tags(s): return set(s.split())

def sub(e,k,**attrs):
    child=E.SubElement(e,q(k)); set_attrs(child,attrs); return child

def set_attrs(e,attrs):
    for k,v in attrs.items(): e.set(q(k),str(v))


# Keep OOXML property order: Word may discard out-of-order formatting. Unknown children are not reordered.
P_ORDER='pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split()
R_ORDER='rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split()
S_ORDER='headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange'.split()


def prop(parent,k,order,**attrs):
    matches=parent.findall(q(k)); require(len(matches)<=1,'duplicate property: '+k)
    el=matches[0] if matches else E.Element(q(k))
    if not matches:
        i=next((i for i,c in enumerate(parent) if isinstance(c.tag,str) and name(c) in order and order.index(name(c))>order.index(k)),len(parent)); parent.insert(i,el)
    el.attrib.clear(); set_attrs(el,attrs); return el


def first(parent,k):
    el=parent.find(q(k))
    if el is None: el=E.Element(q(k)); parent.insert(0,el)
    return el


def on(e): return e is not None and e.get(q('val'),'1') not in ('0','false','off')

def lang(rp,l): prop(rp,'lang',R_ORDER,val=l,eastAsia=l,bidi=l)


def defaults(styles,l):
    dd=first(styles,'docDefaults'); rd=first(dd,'rPrDefault'); rp=first(rd,'rPr'); lang(rp,l)
    for e in styles.iter(q('lang')):
        if not any(isinstance(a.tag,str) and name(a).endswith('Change') for a in e.iterancestors()): set_attrs(e,dict(val=l,eastAsia=l,bidi=l))


def style_bold(styles,p,r,adaptive=False):
    # Style b is a toggle; direct b is absolute. Keep i, vertAlign, etc in place and retain style identity.
    def val(e,k):
        el=e.find(q(k)); return el.get(q('val')) if el is not None else None
    known,default,dd=styles
    def chain(sid):
        seen=set(); ordered=[]
        while sid:
            require(sid in known and sid not in seen,f'missing or circular style: {sid}'); seen.add(sid); st=known[sid]; ordered.append(st); sid=val(st,'basedOn')
        return reversed(ordered)
    pp=p.find(q('pPr')); rp=r.find(q('rPr')); layers=[]
    table=next(p.iterancestors(q('tbl')),None)
    if table is not None:
        ts=table.find(q('tblPr')+'/'+q('tblStyle')); table_sid=ts.get(q('val')) if ts is not None else default.get('table')
        for st in chain(table_sid):
            require(adaptive or not any(x.find(q('rPr')) is not None for x in st.findall(q('tblStylePr'))),'conditional table font needs review')
            layers.append(st)
            if adaptive:
                row=next(p.iterancestors(q('tr')),None)
                cell=next(p.iterancestors(q('tc')),None)
                look=table.find(q('tblPr')+'/'+q('tblLook'))
                if row is None or cell is None or look is None: continue
                # Retain emphasis from active first/last row and column styles.
                rows=table.findall(q('tr')); cells=row.findall(q('tc'))
                if not rows or not cells: continue
                applies={'firstRow':row is rows[0],'lastRow':row is rows[-1],
                         'firstColumn':cell is cells[0],'lastColumn':cell is cells[-1]}
                for variant in st.findall(q('tblStylePr')):
                    kind=variant.get(q('type'))
                    key={'firstCol':'firstColumn','lastCol':'lastColumn'}.get(kind,kind)
                    if applies.get(key) and look.get(q(key)) in ('1','true','on'): layers.append(variant)
    for sid in ((val(pp,'pStyle') if pp is not None else None) or default.get('paragraph'),val(rp,'rStyle') if rp is not None else None): layers.extend(chain(sid))
    base=[]
    for k in ('b','bCs'):
        b=on(dd.find(q(k))) if dd is not None else False
        for st in layers:
            if on(st.find(q('rPr')+'/'+q(k))): b=not b
        if rp is not None and rp.find(q(k)) is not None: b=on(rp.find(q(k)))
        base.append(b)
    # Complex script can have independent bold/face semantics: do not collapse them.
    if rp is not None and rp.find(q('bCs')) is not None and base[0]!=base[1]: require(False,'independent complex-script bold')
    fonts=[]
    for el in [dd]+[st.find(q('rPr')) for st in layers]+[rp]:
        if el is not None and el.find(q('rFonts')) is not None: fonts.extend(el.find(q('rFonts')).attrib.values())
    require(not any(re.search(r'symbol|dingbat|wingdings|webdings',f,re.I) for f in fonts),'symbol-encoded font requires review')
    # An explicit Semibold face is emphasis even in the absence of w:b.
    require(not any(e.tag in (q('rtl'),q('cs')) and on(e) for el in [rp] if el is not None for e in el) or base[0]==base[1],'complex-script emphasis needs review')
    slots={}
    for el in [dd]+[st.find(q('rPr')) for st in layers]+[rp]:
        if el is not None and el.find(q('rFonts')) is not None:
            slots.update(el.find(q('rFonts')).attrib)
    return base[0] or any('semibold' in f.casefold() for k,f in slots.items() if k in (q('ascii'),q('hAnsi')))


def word_faces(profile, family=None, emphasis=None):
    word=profile['word']
    text=(family or word['font']).strip()
    if text.casefold()=='harding': text='Harding Text'
    face=emphasis or (word['emphasis_font'] if text==word['font'] else
                      'Graphik Semibold' if text.casefold()=='graphik' else text)
    for value in (text,face):
        require(value.strip() and not re.search(r'[\x00-\x1f,]',value),'invalid Word font name')
    return text,face.strip()


def font_run(r,p,role,styles,profile,cfg,link_kind,adaptive=False):
    word=profile['word']; bold=style_bold(styles,p,r,adaptive) or cfg.get('semibold',False) or link_kind=='ref'; rp=first(r,'rPr')
    f=word['emphasis_font' if bold else 'font']; color=word['accent'] if role=='caption' or link_kind in ('ref','link') else word['body_colour']
    prop(rp,'rFonts',R_ORDER,ascii=f,hAnsi=f,eastAsia=f,cs=f); use_bold=int(bold and word['emphasis_font']==word['font']); prop(rp,'b',R_ORDER,val=use_bold); prop(rp,'bCs',R_ORDER,val=use_bold)
    prop(rp,'color',R_ORDER,val=color); size=round(cfg.get('pt',word['body']['pt'])*2)
    for k in ('sz','szCs'): prop(rp,k,R_ORDER,val=size)
    if link_kind: prop(rp,'u',R_ORDER,val='single' if link_kind=='link' else 'none')
    lang(rp,word['lang'])


def style_map(styles):
    nodes=styles.findall(q('style')); ids={s.get(q('styleId')):s for s in nodes}; require(len(ids)==len(nodes) and None not in ids,'duplicate or missing style IDs')
    defaults_by_type={s.get(q('type')):s.get(q('styleId')) for s in nodes if s.get(q('default')) in ('1','true','on')}
    require('paragraph' in defaults_by_type,'missing default paragraph style')
    return ids,defaults_by_type,styles.find('/'.join(map(q,('docDefaults','rPrDefault','rPr'))))


ROLES=tags('body title doc_label authors affiliations heading1 si_notes_heading si_references_heading subheading caption inline_math figure table list references toc header footer page_number')


def format_p(p,role,styles,profile,results,*,adaptive=False):
    require(isinstance(role,str) and role in ROLES,f'unknown role {role!r}'); word=profile['word']; base=word['body']
    key={'si_notes_heading':'heading1','si_references_heading':'heading1','figure':'figure_paragraph','page_number':'page_number','inline_math':'body'}.get(role,role)
    cfg=word.get(key,base); cfg=dict(cfg); cfg.setdefault('pt',cfg.get('font_pt',base['pt']))
    pp=first(p,'pPr'); require(adaptive or not pp.findall(q('sectPr')),'multiple sections are unsupported')
    table=next(p.iterancestors(q('tbl')),None); require((role=='table')==(table is not None),'table-cell paragraphs require table role')
    require(not any(e.tag in (q('framePr'),q('textDirection')) for e in pp),'frame/vertical paragraph requires review')
    if role=='figure': require(any(True for _ in p.iter(q('drawing'))) and not ''.join(p.itertext()).strip(),'figure role requires a picture-only paragraph')
    if role=='inline_math': require(next(p.iter('{%s}oMath'%M),None) is not None and next(p.iter('{%s}oMathPara'%M),None) is None,'inline_math requires an inline equation')
    if role=='list':
        num=pp.find(q('numPr'))
        if num is None:
            sid=pp.find(q('pStyle')); sid=sid.get(q('val')) if sid is not None else None; seen=set()
            while sid and sid not in seen:
                seen.add(sid); st=styles[0].get(sid); require(st is not None,'missing list style'); num=st.find(q('pPr')+'/'+q('numPr'))
                if num is not None: break
                based=st.find(q('basedOn')); sid=based.get(q('val')) if based is not None else None
        require(num is not None and num.find(q('numId')) is not None and num.find(q('numId')).get(q('val')) not in (None,'0'),'list needs a direct or inherited numbering ID')
    if role=='page_number': require(any(f.ftype=='PAGE' for f in results.values() if f.para is p),'page_number needs a PAGE field')
    for n in p.iter('{%s}oMath'%M): require(adaptive or role in ('inline_math','table','caption'),'equation requires explicit inline_math, table or caption role')
    if adaptive:
        level=pp.find(q('outlineLvl'))
        old_level=level.get(q('val')) if level is not None else None
        old_break=on(pp.find(q('pageBreakBefore')))
    prop(pp,'keepNext',P_ORDER,val=int(cfg.get('keep_next',False))); prop(pp,'pageBreakBefore',P_ORDER,val=int(role in ('si_notes_heading','si_references_heading')))
    prop(pp,'snapToGrid',P_ORDER,val=0)
    mult=cfg.get('line_multiple',1.15 if role=='doc_label' else None); line=round((mult*240) if mult else base['line_pt']*20)
    prop(pp,'contextualSpacing',P_ORDER,val=0)
    if role not in ('list','toc','references') and pp.find(q('numPr')) is None:
        prop(pp,'ind',P_ORDER,left=0,right=0,firstLine=0)
    rule='auto' if mult else ('exact' if role=='inline_math' else 'atLeast')
    prop(pp,'spacing',P_ORDER,before=round(cfg.get('before_pt',0)*20),after=round(cfg.get('after_pt',base['after_pt'])*20),line=line,lineRule=rule)
    align='center' if role in ('table','page_number') else cfg.get('align',base['align']); prop(pp,'jc',P_ORDER,val=align)
    if key=='heading1' or role=='subheading': prop(pp,'outlineLvl',P_ORDER,val=0 if key=='heading1' else 1)
    elif pp.find(q('outlineLvl')) is not None: prop(pp,'outlineLvl',P_ORDER,val=9)
    if adaptive:
        if old_break: prop(pp,'pageBreakBefore',P_ORDER,val=1)
        if role=='subheading' and old_level in tuple('12345678'):
            prop(pp,'outlineLvl',P_ORDER,val=old_level)
        if next(p.iter('{%s}oMathPara'%M),None) is not None:
            prop(pp,'jc',P_ORDER,val='center')
        if next(p.iter(q('drawing')),None) is not None or next(p.iter('{%s}oMath'%M),None) is not None:
            pp.find(q('spacing')).set(q('lineRule'),'atLeast')
            pp.find(q('spacing')).set(q('line'),str(round(base['line_pt']*20)))
    mark=prop(pp,'rPr',P_ORDER) if pp.find(q('rPr')) is None else pp.find(q('rPr'))
    face=word['emphasis_font'] if cfg.get('semibold') else word['font']
    prop(mark,'rFonts',R_ORDER,ascii=face,hAnsi=face,eastAsia=face,cs=face)
    for k in ('sz','szCs'): prop(mark,k,R_ORDER,val=round(cfg['pt']*2))
    for r in p.iter(q('r')):
        if any(isinstance(a.tag,str) and (a.tag.startswith('{'+M+'}') or name(a).endswith('Change') or a.tag==q('drawing')) for a in r.iterancestors()): continue
        f=results.get(r); link=''
        if f and f.ftype in ('REF','PAGEREF','NOTEREF'): link='ref'
        elif next(r.iterancestors(q('hyperlink')),None) is not None or (f and f.ftype=='HYPERLINK'): link='plain' if role=='references' else 'link'
        font_run(r,p,role,styles,profile,cfg,link,adaptive)


def link_reference(pkg,part,p):
    """Plain DOI/URL wholly within one plain run. Split visual runs only, preserving text and emphasis."""
    import posixpath
    pat=re.compile(r'https?://[^\s<>"\x00-\x1f]+|(?<![\w./])10\.\d{4,9}/[-._;()/:A-Z0-9]+',re.I)
    if not hasattr(pkg,'doi_rels'): pkg.doi_rels={}
    # Compare a match with its containing run, not just the text fragment in that run.
    spans=[]; combined=''
    for child in p:
        if child.tag==q('pPr'): continue
        value=''.join(t.text or '' for t in child.iter(q('t'))); spans.append((len(combined),len(combined)+len(value),child)); combined+=value
    for match in pat.finditer(combined):
        owners=[c for a,b,c in spans if b>match.start() and a<match.end()]; require(len(owners)==1,'DOI or URL spans multiple runs: supply an explicit hyperlink')
    for r in list(p.findall(q('r'))):
        t=r.find(q('t'))
        if t is None or not pat.search(t.text or ''): continue
        require(len(r.findall(q('t')))==1 and all(e.tag in (q('rPr'),q('t')) for e in r),'mixed reference run requires explicit DOI link')
        require(not any(name(e).endswith('Change') for e in r.iter() if isinstance(e.tag,str)),'DOI in historical formatting requires review')
        if p.find('.//'+q('fldChar')) is not None: require(False,'complex reference field with unlinked DOI requires review')
        text=t.text; i=0; index=p.index(r); chunks=[]
        for match in pat.finditer(text):
            value=match[0].rstrip('.,;:');
            while value.endswith(')') and value.count(')')>value.count('('): value=value[:-1]
            require(value and not value.endswith('/'),'ambiguous DOI or URL')
            target=value if value.lower().startswith(('http://','https://')) else 'https://doi.org/'+value
            chunks.extend([(text[i:match.start()],None),(value,target)]); i=match.start()+len(value)
        chunks.append((text[i:],None)); require(''.join(v for v,_ in chunks)==text,'reference text changed')
        for s,link in chunks:
            if not s: continue
            node=copy.deepcopy(r); tt=node.find(q('t')); tt.text=s
            if s!=s.strip(): tt.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
            if link:
                rp=rel_part(part); rr=pkg.doi_rels.get(rp)
                if rr is None:
                    rr=pkg.trees.get(rp)
                    if rr is None: rr=E.Element('{%s}Relationships'%PKG_REL,nsmap={None:PKG_REL})
                    pkg.doi_rels[rp]=rr
                rid=next((e.get('Id') for e in rr if e.get('Type')==R+'/hyperlink' and e.get('TargetMode')=='External' and e.get('Target')==link),None)
                if rid is None:
                    ids={e.get('Id') for e in rr}; j=1
                    while f'rId{j}' in ids: j+=1
                    rid=f'rId{j}'; E.SubElement(rr,'{%s}Relationship'%PKG_REL,Id=rid,Type=R+'/hyperlink',Target=link,TargetMode='External')
                h=E.Element(q('hyperlink')); h.set('{%s}id'%R,rid); h.append(node); node=h
            p.insert(index,node); index+=1
        p.remove(r)


def unify_inner(src,dst,roles_path,*,adaptive=False,word_font=None,word_emphasis=None,profile_name='default'):
    src,dst=Path(src),Path(dst); require(src.suffix.lower()==dst.suffix.lower()=='.docx','expected docx input/output')
    roles=json.loads(Path(roles_path).read_text(encoding='utf-8-sig')); profile=load_profile(profile_name); word=profile['word']; l=word['lang']
    word['font'],word['emphasis_font']=word_faces(profile,word_font,word_emphasis)
    with outputs([dst]) as (stage,):
        pkg=Docx(src); main=pkg.main; doc=pkg.trees[main]; body=doc.find(q('body')); rels=pkg.rels.get(main,{})
        require(not any(n.lower().startswith(('_xmlsignatures/','word/activex/','word/embeddings/')) or 'vbaproject' in n.lower() for n in pkg.raw),'signed, embedded or active package requires review')
        require(all(mode!='External' or typ==R+'/hyperlink' for rr in pkg.rels.values() for typ,mode,_ in rr.values()),'external non-hyperlink relationship')
        sn=[resolve(main,t) for typ,mode,t in rels.values() if typ==R+'/styles' and mode=='Internal']; require(len(sn)==1,'missing/duplicate styles relationship'); sheet=pkg.trees[sn[0]]; styles=style_map(sheet)
        require(all(root.find(q('documentProtection')) is None and root.find(q('writeProtection')) is None for root in pkg.trees.values() if root.tag==q('settings')),'protected document')
        if isinstance(roles,list): roles={main:roles}
        require(isinstance(roles,dict) and set(roles)==set(pkg.stories),'explicit roles required for every story part (including notes/comments/headers)')
        sections=list(doc.iter(q('sectPr')))
        require(sections and sections[-1] is body[-1] and (adaptive or len(sections)==1),'expected a final section')
        allowed=tags('headerReference footerReference pgSz pgMar lnNumType cols docGrid pgNumType titlePg')
        if adaptive: allowed.update(tags('type footnotePr endnotePr paperSrc pgBorders vAlign noEndnote'))
        for section in sections:
            if section is not sections[-1]:
                pp=section.getparent()
                require(pp.tag==q('pPr') and pp.getparent().tag==q('p') and pp.getparent().getparent() is body,'nested or historical section')
            require(all(name(e) in allowed for e in section),'unsupported section property')
        # The first section owns a new default footer. Later sections inherit it
        # unless they already have their own relationship.
        sect=sections[0]
        require(not any(e.tag in (q('mirrorMargins'),q('bookFoldPrinting'),q('gutterAtTop')) for root in pkg.trees.values() if root.tag==q('settings') for e in root),'unsupported page settings')
        changes={}; count=0
        for n,root in pkg.stories.items():
            require(root.tag in {q(k) for k in ('document','hdr','ftr','footnotes','endnotes','comments')},f'unsupported story: {n}')
            for e in root.iter():
                if isinstance(e.tag,str): require(name(e) not in tags('AlternateContent txbxContent sdt altChunk pict object customXml subDoc smartTag sym'),f'{n}: unsupported {name(e)}')
            ps=list(root.iter(q('p'))); rs=roles[n]; require(isinstance(rs,list) and len(rs)==len(ps),f'{n}: paragraph role count mismatch')
            fields,result,code_runs=scan_fields(root)
            for para,role in zip(ps,rs):
                if not adaptive and role=='references' and not any(r in result or r in code_runs for r in para.findall(q('r'))): link_reference(pkg,n,para)
            before=list(events(root,'markup'))
            allowed_fields=tags('PAGE NUMPAGES REF SEQ PAGEREF NOTEREF HYPERLINK TOC')
            if adaptive: allowed_fields.update(tags('SECTION SECTIONPAGES STYLEREF CITATION BIBLIOGRAPHY'))
            for f in fields: require(f.ftype in allowed_fields,f'{n}: unsupported field {f.ftype}')
            for p,r in zip(ps,rs):
                if adaptive and root.tag==q('comments'): continue
                format_p(p,r,styles,profile,result,adaptive=adaptive)
            require(list(events(root,'markup'))==before,f'{n}: protected story content changed'); count+=len(ps)
            if adaptive and root.tag==q('comments'): continue
            for table in root.iter(q('tbl')):
                tp=first(table,'tblPr'); prop(tp,'jc','tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange'.split(),val='center')
            changes[n]=dump(root)
        changes.update({part:dump(t) for part,t in getattr(pkg,'doi_rels',{}).items()})
        defaults(sheet,l)
        # The end-of-paragraph and regenerated field characters inherit the
        # document defaults, even when visible runs have explicit faces.
        dr=sheet.find('/'.join(map(q,('docDefaults','rPrDefault','rPr'))))
        face=word['font']
        prop(dr,'rFonts',R_ORDER,ascii=face,hAnsi=face,eastAsia=face,cs=face)
        for k in ('sz','szCs'): prop(dr,k,R_ORDER,val=round(word['body']['pt']*2))
        for sid in {styles[1]['paragraph'],'PageNumber','Footer','Header'}:
            node=styles[0].get(sid)
            if node is None: continue
            rp=node.find(q('rPr'))
            if rp is None: rp=sub(node,'rPr')
            prop(rp,'rFonts',R_ORDER,ascii=face,hAnsi=face,eastAsia=face,cs=face)
        for n,tree in pkg.trees.items():
            if tree.tag==q('styles') and n!=sn[0]: defaults(tree,l); changes[n]=dump(tree)
            if tree.tag==q('numbering'):
                for e in tree.iter(q('lang')):
                    if not any(isinstance(a.tag,str) and name(a).endswith('Change') for a in e.iterancestors()): set_attrs(e,dict(val=l,eastAsia=l,bidi=l))
                changes[n]=dump(tree)
            if tree.tag=='{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}coreProperties':
                k='{http://purl.org/dc/elements/1.1/}language'; e=tree.find(k)
                if e is None: e=E.SubElement(tree,k)
                e.text=l; changes[n]=dump(tree)
        # Honor existing footer stories; require an explicit centered page-number role there.
        for ref in sect.findall(q('footerReference')):
            typ,mode,t=rels[ref.get('{%s}id'%R)]; require(typ==R+'/footer' and mode=='Internal' and (adaptive or 'page_number' in roles[resolve(main,t)]),'existing footer needs a PAGE paragraph role')
        if not any(e.get(q('type'))=='default' for e in sect.findall(q('footerReference'))):
            require(main=='word/document.xml','noncanonical main part needs existing footer'); target='footer_unify.xml'; n='word/'+target; require(n not in pkg.raw,'new footer part collides')
            rr=pkg.trees[rel_part(main)]; i=1
            while f'rId{i}' in rels: i+=1
            rid=f'rId{i}'
            used={e.get('Id') for e in rr}
            while rid in used: i+=1; rid=f'rId{i}'
            E.SubElement(rr,'{%s}Relationship'%PKG_REL,Id=rid,Type=R+'/footer',Target=target); changes[rel_part(main)]=dump(rr)
            ref=E.Element(q('footerReference')); ref.set(q('type'),'default'); ref.set('{%s}id'%R,rid); sect.insert(sum(c.tag in (q('headerReference'),q('footerReference')) for c in sect),ref)
            from word_safety import xml
            ct=xml(pkg.raw['[Content_Types].xml']); E.SubElement(ct,'{%s}Override'%CT,PartName='/'+n,ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'); changes['[Content_Types].xml']=dump(ct)
            footer=E.Element(q('ftr'),nsmap={'w':W}); p=sub(footer,'p'); fld=sub(p,'fldSimple',instr='PAGE'); r=sub(fld,'r'); sub(r,'t').text='1'; _,res,_=scan_fields(footer); format_p(p,'page_number',styles,profile,res); changes[n]=dump(footer)
        for sect in sections:
            size=sect.find(q('pgSz'))
            landscape=adaptive and size is not None and size.get(q('orient'))=='landscape'
            dims=dict(w=15840,h=12240,orient='landscape') if landscape else dict(w=12240,h=15840)
            prop(sect,'pgSz',S_ORDER,**dims)
            margin=round(word['page']['margin_cm']/2.54*1440)
            hf=round(word['page']['header_footer_cm']/2.54*1440)
            prop(sect,'pgMar',S_ORDER,top=margin,bottom=margin,left=margin,right=margin,header=hf,footer=hf,gutter=0)
            prop(sect,'lnNumType',S_ORDER,countBy=word['line_numbers']['count_by'],restart=word['line_numbers']['restart'])
            cols=prop(sect,'cols',S_ORDER,num=1)
            for c in list(cols): cols.remove(c)
        line=styles[0].get('LineNumber')
        if line is None: line=sub(sheet,'style',type='character',styleId='LineNumber'); sub(line,'name',val='line number')
        require(line.get(q('type'))=='character','LineNumber must be character style'); rp=line.find(q('rPr'))
        if rp is None: rp=sub(line,'rPr')
        f=word['font']; prop(rp,'rFonts',R_ORDER,ascii=f,hAnsi=f,eastAsia=f,cs=f); lang(rp,l)
        for k in ('sz','szCs'): prop(rp,k,R_ORDER,val=round(word['line_numbers']['font_pt']*2))
        changes[main]=dump(doc); changes[sn[0]]=dump(sheet); pkg.write(stage,changes)
    return count


def unify(src,dst,roles_path,*,word_font=None,word_emphasis=None,profile_name='default'):
    try: return unify_inner(src,dst,roles_path,word_font=word_font,word_emphasis=word_emphasis,profile_name=profile_name)
    except (ValueError,OSError,KeyError) as exc: raise Refusal(str(exc)) from exc

if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('input'); ap.add_argument('output'); ap.add_argument('--roles',required=True); ap.add_argument('--word-font'); ap.add_argument('--word-emphasis'); ap.add_argument('--profile',default='default'); args=ap.parse_args()
    try: print(f'Formatted {unify(args.input,args.output,args.roles,word_font=args.word_font,word_emphasis=args.word_emphasis,profile_name=args.profile)} explicit paragraphs. Fields, math and historical markup are preserved, not regenerated or visually certified.')
    except Exception as exc: sys.exit(f'REFUSED: {exc}')
