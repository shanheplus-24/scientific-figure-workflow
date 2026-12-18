"""Check explicit OMML text and property characters in every story against actual declared fonts.
Missing glyphs, mismatched/implicit math font, or ambiguous ordinary/overridden text return nonzero.
This cmap audit does not validate shaping, stretchy variants, or Word/PDF rendering.
"""
import argparse
import sys
from collections import Counter
from wordcommon import M,W,find_font_file,font_cmap,load_profile
from word_safety import Docx,q

m=lambda n:'{%s}%s'%(M,n)


def audit(pkg,expected,lookup):
    missing=Counter(); review=Counter(); chars=0
    declared=[e.get(m('val')) for root in pkg.trees.values() if root.tag==q('settings') for e in root.findall(m('mathPr')+'/'+m('mathFont'))]
    family=declared[0] if len(declared)==1 and declared[0] else None
    def inspect(name,font,text):
        nonlocal chars
        chars+=len(text)
        if not font:
            review[(name,'actual font not explicit')]+=1; return
        cmap=lookup(font)
        if cmap is None: review[(name,f'font unavailable: {font}')]+=1; return
        for c in text:
            if c not in '\r\n\t' and ord(c) not in cmap: missing[(name,font,ord(c))]+=1
    for name,root in pkg.stories.items():
        if not any(isinstance(e.tag,str) and e.tag.startswith('{'+M+'}') for e in root.iter()): continue
        if not family or family.casefold()!=expected.casefold(): review[(name,f'actual math font {family!r}, profile {expected!r}')]+=1
        for e in root.iter():
            if e.tag in {m(k) for k in ('begChr','endChr','sepChr','chr')}:
                if e.get(m('val')) is None: review[(name,'unspecified OMML property character')]+=1
                # Missing declarations are not treated as a pass; check requested target too.
                else: inspect(name,family or expected,e.get(m('val')))
                parent=e.getparent(); ctrl=parent.find(m('ctrlPr'))
                if ctrl is not None and ctrl.find('.//'+q('rFonts')) is not None: review[(name,'property character has control font override')]+=1
            elif e.tag==m('t'):
                run=e.getparent(); rp=run.find(q('rPr')); mp=run.find(m('rPr')); actual=family or expected
                nor=mp.find(m('nor')) if mp is not None else None
                ordinary=nor is not None and nor.get(m('val'),'1') not in ('0','false','off')
                fonts=rp.find(q('rFonts')) if rp is not None else None
                if fonts is not None:
                    vals={v for k,v in fonts.attrib.items() if k in (q('ascii'),q('hAnsi'),q('eastAsia'),q('cs'))}
                    if len(vals)==1 and all(not k.lower().endswith('theme') for k in fonts.attrib):
                        actual=next(iter(vals)); text=e.text or ''
                        if any(ord(c)>127 for c in text) and not all(fonts.get(q(k)) for k in ('hAnsi','cs','eastAsia')): review[(name,'non-ASCII font slot unresolved')]+=1
                        if actual.casefold()!=expected.casefold(): review[(name,f'run font differs from profile: {actual}')]+=1
                    else: actual=None
                elif ordinary: actual=None
                if rp is not None and rp.find(q('rStyle')) is not None: review[(name,'inherited math character style')]+=1
                inspect(name,actual,e.text or '')
    return missing,review,chars


def main():
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('docx'); ap.add_argument('--profile',default='default'); ap.add_argument('--font-dir',action='append',default=[]); args=ap.parse_args()
    from functools import lru_cache
    @lru_cache(None)
    def lookup(family):
        path,index=find_font_file(family,args.font_dir); return font_cmap(path,index) if path else None
    missing,review,n=audit(Docx(args.docx),load_profile(args.profile)['fonts']['math'],lookup)
    for (part,font,code),count in missing.items(): print(f'MISSING {part}: {font} U+{code:04X} x{count}')
    for (part,why),count in review.items(): print(f'REVIEW {part}: {why} x{count}')
    print(f'{n} explicit characters; {sum(missing.values())} missing, {sum(review.values())} review. Not a render test.'); return int(bool(missing or review))

if __name__=='__main__':
    sys.stdout.reconfigure(encoding='utf-8'); sys.exit(main())
