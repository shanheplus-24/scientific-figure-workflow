"""Insert SVGs into isolated, plain-text placeholder paragraphs of the main story. Word only opens private seeds.
The manuscript is changed at OPC level; settings, revisions, other stories and unrelated ZIP parts are untouched.
Usage: word_insert_svgs.py INPUT.docx SVG_DIR NEW.docx NEW.log --text-width PT [--pattern QQSVGFIG{n:02d}QQ]
"""
import argparse
import math
import posixpath
import re
import string
import tempfile
from pathlib import Path
from lxml import etree as E
from word_safety import CT,PR,R,Docx,q,check,dump,outputs,rel_part,resolve,xml
from word_com_guard import private_word
from word_svg_fallback import EMBED,WP,SVG,A,ASVG,dimensions,generate

UNIT={'mm':72/25.4,'cm':72/2.54,'in':72,'pt':1,'px':.75,'':.75}


def svg_size_pt(path):
    root=xml(path.read_bytes()); check(root.tag=='{%s}svg'%SVG,'not an SVG'); vals=[]
    for attr in ('width','height'):
        m=re.fullmatch(r'([0-9]+(?:\.[0-9]*)?|\.[0-9]+)\s*(mm|cm|in|pt|px)?',(root.get(attr) or '').strip()); check(m,f'unsupported SVG {attr}: {path}')
        val=float(m[1])*UNIT[m[2] or '']; check(math.isfinite(val) and val>0,'invalid SVG size'); vals.append(val)
    return vals


def inputs(folder,pattern):
    fields=list(string.Formatter().parse(pattern)); check([k for _,k,_,_ in fields if k is not None]==['n'],'expected one {n} slot')
    regex=''; files={}
    for literal,k,fmt,conv in fields:
        regex+=re.escape(literal)
        if k is not None:
            check(not conv and re.fullmatch(r'(?:0\d{1,2})?d?',fmt),'unsupported numeric placeholder format'); regex+=r'[0-9]+'
    check(any(lit for lit,_,_,_ in fields),'placeholder requires literal text')
    for p in sorted(Path(folder).glob('*.svg')):
        m=re.search(r'[0-9]+',p.stem); check(m,f'filename without a figure number: {p}')
        token=pattern.format(n=int(m[0])); check(token not in files,f'duplicate SVG number: {p} and {files.get(token)}'); files[token]=p
    check(files,'no SVG inputs'); return files,re.compile(regex)


def plan(pkg,files,regex):
    hits={}
    for name,root in pkg.stories.items():
        depth=0
        for e in root.iter():
            if e.tag==q('fldChar'):
                op=e.get(q('fldCharType')); depth+=(op=='begin')-(op=='end')
            if e.tag!=q('p'): continue
            text=''.join(n.text or '' for n in e.iter(q('t'),q('delText'),q('instrText'),q('delInstrText')) if next(n.iterancestors(q('p'))) is e)
            if not regex.search(text): continue
            check(name==pkg.main and e.getparent().tag==q('body') and depth==0 and text in files and text not in hits, f'ambiguous, protected, unexpected or repeated placeholder: {text!r}')
            runs=e.findall(q('r')); check(len(runs)==1 and all(c.tag in (q('pPr'),q('r')) for c in e),'placeholder must be an isolated run')
            t=runs[0].findall(q('t')); check(len(t)==1 and t[0].text==text and all(c.tag in (q('rPr'),q('t')) for c in runs[0]),'placeholder must be plain text')
            check(not any(isinstance(x.tag,str) and (x.tag.endswith('Change') or x.tag in (q('ins'),q('del'),q('moveFrom'),q('moveTo'))) for x in e.iter()),'placeholder has existing revision')
            hits[text]=t[0]
    check(set(files)==set(hits),f'missing placeholders: {sorted(set(files)-set(hits))}'); return hits


def insert(src,svg_dir,dst,log,text_width,pattern='QQSVGFIG{n:02d}QQ'):
    check(math.isfinite(text_width) and text_width>0,'invalid text column width')
    with outputs([dst,log]) as (stage,report):
        pkg=Docx(src); files,regex=inputs(svg_dir,pattern); hits=plan(pkg,files,regex)
        layout={}
        for key,p in files.items():
            w,h=svg_size_pt(p); scale=min(1,text_width/w); layout[key]=dimensions(w*scale,h*scale)
        rp=rel_part(pkg.main); rr=pkg.trees.get(rp)
        if rr is None: rr=E.Element('{%s}Relationships'%PR,nsmap={None:PR})
        import hashlib
        digest=lambda data:hashlib.sha256(data).hexdigest()
        ct=xml(pkg.raw['[Content_Types].xml']); changes={}; records=[]; placed={}
        positions={p:i for i,p in enumerate(pkg.trees[pkg.main].find(q('body')))}
        existing={n.casefold() for n in pkg.raw}; rids={e.get('Id') for e in rr}
        docid=max([0]+[int(e.get('id')) for root in pkg.stories.values() for e in root.iter('{%s}docPr'%WP)])
        with tempfile.TemporaryDirectory() as work, private_word(work) as app:
            for i,(key,p) in enumerate(files.items(),1):
                w,h=layout[key]
                with tempfile.TemporaryDirectory(dir=work) as wd:
                    drawing,oldids,png,svg=generate(app,wd,p,w,h,Path(wd)/'picture.docx')
                # Do not transplant unexpected package references or Word-generated identity extensions.
                refs=[(e,k) for e in drawing.iter() for k in e.attrib if k.startswith('{'+R+'}')]; check(len(refs)==2 and all(k==EMBED for _,k in refs),'unhandled drawing reference')
                dpr=drawing.findall('.//{%s}docPr'%WP); check(len(dpr)==1,'invalid drawing identity'); docid+=1; dpr[0].set('id',str(docid)); dpr[0].set('name',f'Picture {docid}')
                for el in drawing.iter():
                    for k in list(el.attrib):
                        if k in ('{http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing}anchorId','{http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing}editId'): del el.attrib[k]
                for rid,ext,data,mime in zip(oldids,('png','svg'),(png,svg),('image/png','image/svg+xml')):
                    target=f'media/inserted-{i}.{ext}'; name=posixpath.join(posixpath.dirname(pkg.main),target); check(name.casefold() not in existing,f'media name already exists: {name}'); existing.add(name.casefold())
                    j=1
                    while f'rId{j}' in rids: j+=1
                    new=f'rId{j}'; rids.add(new); E.SubElement(rr,'{%s}Relationship'%PR,Id=new,Type=R+'/image',Target=target)
                    ref=[(e,k) for e,k in refs if e.get(k)==rid]; check(len(ref)==1,'ambiguous picture reference')
                    # Remap simultaneously below (source and destination IDs may overlap).
                    ref[0][0].set(EMBED,'__new_'+new)
                    E.SubElement(ct,'{%s}Override'%CT,PartName='/'+name,ContentType=mime); changes[name]=data
                for e,k in refs: e.set(k,e.get(k).removeprefix('__new_'))
                old=hits[key]; pos=positions[old.getparent().getparent()]; placed[pos]=(w,h,digest(png),digest(svg))
                check(svg==p.read_bytes(),f'input SVG changed during insertion: {p}')
                old.getparent().replace(old,drawing); records.append(f'{key}\t{p.name}\t{w:.3f} x {h:.3f} pt\tsvg-sha256={digest(svg)}\tpng-sha256={digest(png)}')
        changes.update({pkg.main:dump(pkg.trees[pkg.main]),rp:dump(rr),'[Content_Types].xml':dump(ct)})
        pkg.write(stage,changes); final=Docx(stage); body=final.trees[final.main].find(q('body'))
        check(all(final.raw[n]==b for n,b in pkg.raw.items() if n not in changes),'unrelated story/part changed during insertion')
        for pos,(w,h,hp,hs) in placed.items():
            drawing=body[pos].find(q('r')+'/'+q('drawing')); check(drawing is not None,'inserted drawing not at expected placeholder')
            blip=drawing.find('.//{%s}blip'%A); sv=blip.find('.//{%s}svgBlip'%ASVG) if blip is not None else None; check(sv is not None,'final fallback/SVG no longer paired')
            for el,checksum in ((blip,hp),(sv,hs)):
                target=final.rels[final.main][el.get(EMBED)][2]; check(digest(final.raw[resolve(final.main,target)])==checksum,'published picture part hash mismatch')
            size=drawing.find('.//{%s}extent'%WP); check(size is not None and all(abs(int(size.get(k))/12700-v)<=0.1 for k,v in (('cx',w),('cy',h))),'final picture extent mismatch')
        report.write_text('\n'.join(records)+'\n',encoding='utf-8')

if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__)
    for k in ('src','svg_dir','dst','log'): ap.add_argument(k)
    ap.add_argument('--text-width',type=float,required=True); ap.add_argument('--pattern',default='QQSVGFIG{n:02d}QQ'); insert(**vars(ap.parse_args()))
