"""Switch blank-only PDF text objects to an existing same-style simple font on the page.
Usage: pdf_space_font_swap.py in.pdf out.pdf report.txt [--from Arial] [--to Graphik]

Uses qpdf's content/object parser (pikepdf); names, escaped strings, arrays, comments and
stream boundaries follow PDF syntax, not regexes. Page resources are private copies. An
unresolved scope, a visible/inherited use, or a remaining fallback font is *not* a success.
Checks glyph text/positions and exact rendered pixels after reopening. Conservative subset:
no editing nested resource scopes, forms using inherited resources, or customized encodings.
Needs PyMuPDF and pikepdf. Output and report must not exist. Never changes the input.
"""
import argparse
import math
import os
import re
import sys
import tempfile
from collections import Counter
from pathlib import Path

import pikepdf as pk
import pymupdf as fitz


def require(cond,msg):
    if not cond:raise ValueError(msg)


def save_checked(pdf,out,verify):
    """Publish only a fully reopened, verified PDF; never replace existing files/links."""
    path=Path(out);require(not path.exists() and not path.is_symlink(),'output already exists');require(not pdf.is_encrypted,'encrypted PDF unsupported')
    require(not any(isinstance(o,pk.Dictionary) and str(o.get('/Type'))=='/Sig' for o in pdf.objects),'signed PDF not rewritten')
    mode=str(pdf.Root.get('/PageMode'));fd,tmp=tempfile.mkstemp(prefix='.pdf-check-',suffix='.pdf',dir=path.parent);os.close(fd)
    try:
        pdf.save(tmp,fix_metadata_version=False)
        with pk.open(tmp) as check:require(str(check.Root.get('/PageMode'))==mode,'catalog PageMode changed')
        verify(tmp);os.link(tmp,path)
    finally:Path(tmp).unlink(missing_ok=True)


def base(font):
    return re.sub(r'^[A-Z]{6}\+','',str(font.get('/BaseFont','')).lstrip('/'))


def family(font,name):
    # No prefix matches to unrelated families such as ArialNova/ArialNarrow.
    suffix=base(font)[len(name):] if base(font).casefold().startswith(name.casefold()) else None
    return suffix is not None and re.fullmatch(r'[-,]?(?:Regular|Roman|SemiBold|BoldItalic|BoldOblique|Bold|Italic|Oblique|Medium)?(?:MT|PSMT)?',suffix,re.I) is not None


def style(font):
    n=base(font).lower();return ('semibold' if 'semibold' in n else 'bold' if 'bold' in n else 'regular', 'italic' in n or 'oblique' in n)


def simple(font,require_width):
    if str(font.get('/Subtype')) not in ('/TrueType','/Type1') or str(font.get('/Encoding')) not in ('/WinAnsiEncoding','/MacRomanEncoding','/StandardEncoding'):return False
    widths=font.get('/Widths');first=int(font.get('/FirstChar',0))
    return not require_width or (widths is not None and 0<=32-first<len(widths) and float(widths[32-first])>0)


SHOW={'Tj','TJ',"'",'"'}
TEXT={'Tf','Tm','Td','TD','T*','Tc','Tw','Tz','TL','Ts','Tr',*SHOW}
OPS=set('q Q cm w J j M d ri i gs m l c v y h re S s f F f* B B* b b* n W W* CS cs SC SCN sc scn G g RG rg K k sh Do MP DP BMC BDC EMC BT ET'.split())|TEXT


def spaces(ins):
    op=str(ins.operator);args=ins.operands
    if op=='TJ':
        if len(args)!=1 or not isinstance(args[0],pk.Array):return False
        seq=[v for v in args[0] if isinstance(v,pk.String)]
        if any(not isinstance(v,pk.String) and not isinstance(v,(float,int)) and type(v).__name__!='Decimal' for v in args[0]):return False
    else:
        if len(args)!=(3 if op=='"' else 1) or not isinstance(args[-1],pk.String):return False
        seq=[args[-1]]
    return bool(seq) and any(bytes(v) for v in seq) and all(bytes(v).strip(b' ')==b'' for v in seq)


def safe_scope(page,res):
    require(not any(str(a.get('/Subtype'))!='/Link' or a.get('/AP') is not None for a in page.obj.get('/Annots',[])),'annotation appearance scope not audited')
    require(not res.get('/Pattern') and not any(str(o.get('/Subtype'))=='/Form' for _,o in res.get('/XObject',{}).items()),'Form/pattern scope not audited')
    require(not any('/Font' in o or str(o.get('/SMask','/None'))!='/None' for _,o in res.get('/ExtGState',{}).items()),'graphics-state font/mask scope not audited')
    require(not any(str(f.get('/Subtype'))=='/Type3' for _,f in res.Font.items()),'Type3 resource scope not audited')


def patch_page(pdf,page,num,frm,to,rows):
    res=page.Resources;fonts=res.get('/Font',{});bad={str(k):f for k,f in fonts.items() if family(f,frm)}
    if not bad:return 0
    safe_scope(page,res);ops=list(pk.parse_content_stream(page));start=None;switched=Counter();ops_seen=Counter()
    for i,ins in enumerate(ops):
        op=str(ins.operator);require(op in OPS,f'p{num}: unsupported operator {op}')
        if op=='BT':require(start is None,'nested BT');start=i;active=None;names=set();tf=[];shows=[]
        elif op=='ET':
            require(start is not None,'ET without BT');start=None
            if not names.intersection(bad):continue
            require(len(names)==1 and shows and all(spaces(s) for s in shows),f'p{num}: {names} visible/mixed/unproved use, resources retained')
            name=next(iter(names));src=bad[name];require(simple(src,False),f'p{num}: source encoding not proven simple')
            targets=[str(k) for k,f in fonts.items() if family(f,to) and style(f)==style(src) and simple(f,True)]
            require(len(targets)==1,f'p{num}: missing/ambiguous same-style {to} resource')
            for j in tf:ops[j]=pk.ContentStreamInstruction([pk.Name(targets[0]),ops[j].operands[1]],pk.Operator('Tf'))
            switched[name]+=1;rows.append(f'p{num}: {name} -> {targets[0]} (blank-only BT)')
        elif start is not None:
            require(op in TEXT,f'p{num}: unhandled operator in BT: {op}')
            if op=='Tf':
                require(len(ins.operands)==2 and isinstance(ins.operands[0],pk.Name),'malformed Tf');active=str(ins.operands[0]);require(active in fonts,f'unresolved Tf {active}')
                names.add(active);tf.append(i);ops_seen[active]+=1
            if op in SHOW:require(active is not None,'text uses inherited font state');shows.append(ins)
        else:require(op not in TEXT,'text operator outside BT')
    require(start is None,'unterminated BT')
    require(set(bad)==set(switched),f'p{num}: unused or unresolved fallback {set(bad)-set(switched)}; not deleted')
    remain={str(o.operands[0]) for o in ops if str(o.operator)=='Tf'}; require(not remain.intersection(bad),'live Tf after replacement')
    # Never edit a shared content stream or resource dictionary in place.
    r=pk.Dictionary(res);f=pk.Dictionary(fonts)
    for name in switched:del f[name]
    r.Font=f;page.Resources=r;page.Contents=pdf.make_stream(pk.unparse_content_stream(ops));return sum(switched.values())


def trace(page):
    # Unlike plain text extraction, this includes character codes and placement of painted glyphs.
    return [(c[0],tuple(round(v,3) for v in c[2]),span['type']) for span in page.get_texttrace() for c in span['chars']]


def swap(src,out,report,frm='Arial',to='Graphik'):
    paths=[Path(n).resolve() for n in (src,out,report)];require(len(set(paths))==3 and not any(Path(p).exists() or Path(p).is_symlink() for p in (out,report)),'input/output collision or existing output')
    rows=[];count=0
    try:
        require(bool(frm and to) and frm.casefold()!=to.casefold(),'invalid source/target families')
        with pk.open(src) as pdf,fitz.open(src) as orig:
            for i,page in enumerate(pdf.pages,1):
                fonts=page.Resources.get('/Font',{})
                source_names={base(o) for _,o in fonts.items() if family(o,frm)}
                count+=patch_page(pdf,page,i,frm,to,rows)
                if source_names:
                    glyphs=[c for span in orig[i-1].get_texttrace() if re.sub(r'^[A-Z]{6}\+','',span['font']) in source_names for c in span['chars']]
                    require(glyphs and all(c[0]==32 and c[1]!=0 for c in glyphs),f'p{i}: visible/non-space or unproved decoded fallback glyphs; resources retained')
            def check(tmp):
                with pk.open(tmp) as updated,fitz.open(tmp) as render:
                    left=[base(o) for o in updated.objects if isinstance(o,pk.Dictionary) and str(o.get('/Type'))=='/Font' and family(o,frm)]
                    require(not left,f'remaining reachable font resources: {left}')
                    require(len(orig)==len(render),'page count changed')
                    for a,b in zip(orig,render):
                        require(trace(a)==trace(b),f'p{a.number+1}: character trace/position changed')
                        x=a.get_pixmap(dpi=144,alpha=True);y=b.get_pixmap(dpi=144,alpha=True)
                        require((x.width,x.height,x.samples)==(y.width,y.height,y.samples),f'p{a.number+1}: rendered pixels changed')
            save_checked(pdf,out,check)
        rows.append(f'{count} blank-only text objects switched; no remaining {frm} font resources; all pages render-identical at 144 dpi.')
    except Exception as exc:
        rows.append(f'UNCOVERED: {exc}; no verified PDF published');raise
    finally:
        with Path(report).open('x',encoding='utf-8') as f:f.write('\n'.join(rows)+'\n')
    print(rows[-1])


if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('src');p.add_argument('dst');p.add_argument('report');p.add_argument('--from',dest='frm',default='Arial');p.add_argument('--to',default='Graphik');a=p.parse_args()
    try:swap(a.src,a.dst,a.report,a.frm,a.to)
    except Exception as exc:print(f'UNCOVERED: {exc}',file=sys.stderr);sys.exit(2)
