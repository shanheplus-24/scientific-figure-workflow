"""Infer manuscript roles, reuse the checked formatter and verify all original stories."""
import hashlib
import json
import re
from pathlib import Path
from copy import deepcopy
from wordcommon import M, R, StyleSheet, classify, para_text, q, scan_fields
from word_safety import Docx, outputs, resolve
from word_unify import unify_inner, require
from docx_text_compare import events

CAP = re.compile(r'^(?:(?:supplementary|extended data)\s+)?(?:fig(?:ure)?\.?|table|补充图|补充表|图|表)\s*[Ss]?\d+[a-z]?(?:\s*[|:：.、。]|[\s\u3000]+(?!shows?\b|presents?\b|illustrates?\b|summarizes?\b))', re.I)
HEAD = re.compile(r'^(abstract|introduction|results(?: and discussion)?|discussion|methods|materials and methods|conclusions?|acknowledg[e]?ments?|data availability|author contributions|摘要|引言|方法|实验方法|材料与方法|结果|结果与讨论|讨论|结论|致谢|附录)[:：]?$' ,re.I)
REF = re.compile(r'^(?:\d+[.、]?\s*)?(?:references|bibliography|参考文献)[:：]?$',re.I)


def infer(pkg):
    rels = pkg.rels[pkg.main]
    style = next(resolve(pkg.main,t) for typ,mode,t in rels.values() if typ == R+'/styles' and mode=='Internal')
    sheet = StyleSheet(pkg.trees[style])
    hints = {h.p:h for h in classify(pkg.trees[pkg.main],sheet)[0]}
    roles, review, outlines = {}, [], {}
    for part, root in pkg.stories.items():
        seq = roles[part] = []
        pages = {f.para for f in scan_fields(root)[0] if f.ftype=='PAGE'}
        refs = False
        for i,p in enumerate(root.iter(q('p'))):
            hint = hints.get(p)
            s = para_text(p,'accept').strip()
            style_name = sheet.name(sheet.para_style(p) or '') or ''
            folded = style_name.casefold().replace(' ','')
            level = re.fullmatch(r'(?:heading|标题)([1-9])',folded)
            pic = next(p.iter(q('drawing')),None) is not None
            equation = next(p.iter('{%s}oMath'%M),None) is not None
            numbered = p.find(q('pPr')+'/'+q('numPr')+'/'+q('numId'))
            role = hint.role if hint else 'body'
            if next(p.iterancestors(q('tbl')),None) is not None:
                role = 'table'
            elif root.tag == q('comments'):
                role = 'body'
            elif p in pages and root.tag in (q('hdr'),q('ftr')):
                role = 'page_number'
            elif root.tag in (q('hdr'),q('ftr')):
                role = 'header' if root.tag==q('hdr') else 'footer'
            elif root.tag!=q('document'):
                role = 'body'
            elif role=='toc' or folded.startswith('toc'):
                role = 'toc'
            elif REF.fullmatch(s):
                refs,role = True,'heading1'
            elif role=='caption' or folded in ('caption','题注') or CAP.match(s):
                role = 'caption'
                if folded not in ('caption','题注'): review.append([part,i,'inferred caption'])
            elif level or HEAD.fullmatch(s) or re.fullmatch(r'\d+(?:\.\d+)+[.)]?\s+[^.。!?]{1,100}',s):
                depth = int(level[1]) if level else (2 if re.match(r'\d+\.',s) else 1)
                refs,role = False,('heading1' if depth==1 else 'subheading')
                if depth>2: outlines[i] = depth-1
            elif pic and not s and not ''.join(p.itertext()).strip():
                role = 'figure'
            elif role=='reference' or (refs and s) or 'bibliography' in folded:
                role = 'references'
            elif numbered is not None and numbered.get(q('val')) not in ('0',None):
                role = 'list'
            elif role=='list' and numbered is None and p.find(q('pPr')+'/'+q('pStyle')) is not None:
                role='list'
            elif equation and next(p.iter('{%s}oMathPara'%M),None) is None:
                role = 'inline_math'
            elif role in ('title','authors','heading1','subheading','doc_label','affiliation'):
                role = 'affiliations' if role=='affiliation' else role
                review.append([part,i,'inferred '+role])
            elif folded in ('title','标题'):
                role = 'title'
            else:
                role = 'body'
                if i==0 and s and len(s)<175: review.append([part,i,'possible unstyled title'])
            if pic and s: review.append([part,i,'mixed drawing and text'])
            if equation: review.append([part,i,'verify equation glyphs and vertical clearance'])
            seq.append(role)
        if root.tag==q('ftr') and not pages: review.append([part,None,'existing footer has no PAGE field'])
    return roles,review,outlines


def signature(root,view):
    # Ignore only the managed table alignment and newly created default footer link.
    root=deepcopy(root)
    for table in root.iter(q('tbl')):
        pr=table.find(q('tblPr'))
        if pr is not None:
            for child in pr.findall(q('jc')): pr.remove(child)
            if not len(pr) and not pr.attrib: table.remove(pr)
    return [x for x in events(root,view) if not (len(x)>1 and x[0] in ('open','close') and x[1]==q('footerReference'))]


def auto_word(src,dst,work,override=None,*,word_font=None,word_emphasis=None,profile_name='default'):
    src,work=Path(src),Path(work)
    original=Docx(src)
    digest=hashlib.sha256(src.read_bytes()).hexdigest()
    roles,review,outlines=infer(original)
    if override:
        custom=json.loads(Path(override).read_text(encoding='utf-8-sig'))
        require(custom['sha256']==digest,'role map belongs to another input')
        roles=custom['roles']
    from word_unify import word_faces,load_profile
    faces=word_faces(load_profile(profile_name),word_font,word_emphasis)
    report={'drawings':len(list(original.trees[original.main].iter(q('drawing')))), 'word_fonts':faces,'sha256':digest,'roles':roles,'review':review,'sections':len(list(original.trees[original.main].iter(q('sectPr')))),
            'tables':len(list(original.trees[original.main].iter(q('tbl'))))}
    report['review'] += [[original.main,i,'verify spanning cells and final width'] for i,t in
                         enumerate(original.trees[original.main].iter(q('tbl'))) if any(True for _ in t.iter(q('gridSpan'),q('vMerge'),q('tbl')) if _ is not t)]
    with (work/'word-plan.json').open('x',encoding='utf-8') as f:
        json.dump(report,f,indent=2,ensure_ascii=False)
    with outputs([dst]) as (target,):
        path=work/'roles.json'
        with path.open('x',encoding='utf-8') as f: json.dump(roles,f)
        candidate=target.parent/('stage-'+target.name)
        unify_inner(src,candidate,path,adaptive=True,word_font=word_font,word_emphasis=word_emphasis,profile_name=profile_name)
        ready=Docx(candidate)
        paras=list(ready.trees[ready.main].iter(q('p')))
        for i,depth in outlines.items():
            if roles[ready.main][i]=='subheading':
                paras[i].find(q('pPr')+'/'+q('outlineLvl')).set(q('val'),str(depth))
        from word_safety import dump
        ready.write(target,{ready.main:dump(ready.trees[ready.main])})
        final=Docx(target)
        for n,root in original.stories.items():
            for view in ('accept','reject','markup'):
                require(signature(root,view)==signature(final.stories[n],view),f'{n}: {view} content changed')
            require(len(list(root.iter(q('sectPr'))))==len(list(final.stories[n].iter(q('sectPr')))), 'section count changed')
            for tag in ('footerReference','headerReference'):
                for i,sect in enumerate(root.iter(q('sectPr'))):
                    new=list(final.stories[n].iter(q('sectPr')))[i]
                    for ref in sect.findall(q(tag)):
                        require(any(r.attrib==ref.attrib for r in new.findall(q(tag))), 'lost header or footer relationship')
        for n,data in original.raw.items():
            if n.startswith('word/media/'): require(final.raw[n]==data,'media changed')
        require(hashlib.sha256(src.read_bytes()).hexdigest()==digest,'input changed during formatting')
    return report
