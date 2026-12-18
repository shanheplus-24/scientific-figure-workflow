"""Strict offline content comparison of transitional DOCX stories (not a layout or pixel comparison).
Usage: docx_text_compare.py BEFORE.docx AFTER.docx NEW-report.txt. Differences exit 1; invalid input exits 2.
TOC results are included. Formatting alone and media byte changes are outside this comparison.
"""
import argparse
import difflib
import sys
from lxml import etree as E
from word_safety import Docx, W, M, q, outputs


def events(node, view):
    if not isinstance(node.tag, str): return
    t = node.tag
    if view == 'accept' and t in (q('del'),q('moveFrom')): return
    if view == 'reject' and t in (q('ins'),q('moveTo')): return
    if (t.startswith('{'+W+'}') and E.QName(node).localname.endswith('Change')) or (view=='markup' and t in ('{%s}oMath'%M,'{%s}oMathPara'%M,'{%s}mathPr'%M)):
        # Historical property snapshots and complete OMML (including control fonts/properties) are immutable.
        def tree(el):
            return (el.tag,tuple(sorted(el.attrib.items())),el.text if not len(el) else None,tuple(tree(c) for c in el if isinstance(c.tag,str)))
        yield ('history',tree(node)); return
    if t in (q('pPr'),q('rPr'),q('sectPr')):
        # Keep paragraph/section revision payloads, links to stories, list identity and paragraph-mark revisions.
        for e in node:
            if isinstance(e.tag,str) and (e.tag.endswith('Change') or e.tag in (q('pStyle'),q('numPr'),q('sectPr'),q('rPr'),q('ins'),q('del'),q('moveFrom'),q('moveTo'),q('headerReference'),q('footerReference'))):
                yield from events(e,view)
        return
    if t in (q('t'),q('delText')):
        yield ('text', node.text or ''); return
    if t == q('r'):
        for e in node: yield from events(e,view)
        return
    attrs = tuple(sorted((k,v) for k,v in node.attrib.items() if not k.startswith('{'+W+'}rsid')))
    yield ('open',t,attrs)
    if node.text and (node.text.strip() or t in (q('instrText'),q('delInstrText'),'{%s}t'%M)):
        yield ('value',node.text)
    for e in node: yield from events(e,view)
    yield ('close',t)


def snapshot(pkg):
    rows = {}
    for name,t in pkg.stories.items():
        emphasis=[]
        for run in t.iter(q('r')):
            rp=run.find(q('rPr')); props=[]
            if rp is not None:
                for el in rp:
                    if el.tag in {q(v) for v in ('i','iCs','vertAlign','rStyle','vanish','strike','dstrike','smallCaps','caps','u','b','bCs')}:
                        props.append((el.tag,tuple(sorted(el.attrib.items()))))
                fonts=rp.find(q('rFonts'))
                if fonts is not None and any('semibold' in v.casefold() for v in fonts.attrib.values()): props.append(('semibold',True))
            text=''.join(el.text or '' for el in run if el.tag in (q('t'),q('delText')))
            if not text: continue
            props=tuple(sorted(props));
            if emphasis and emphasis[-1][0]==props: emphasis[-1][1].append(text)
            else: emphasis.append((props,[text]))
        rows[(name,'semantic character markup')]=[(props,''.join(seq)) for props,seq in emphasis]
        for view in ('accept','reject','markup'):
            seq=[]
            for item in events(t,view):
                if item[0]=='text' and seq and seq[-1][0]=='text': seq[-1]=('text',seq[-1][1]+item[1])
                else: seq.append(item)
            rows[(name,view)] = seq
    rows[('package','relationships')] = sorted((src,rid,*r) for src,rr in pkg.rels.items() for rid,r in rr.items())
    rows[('package','part types')] = sorted(pkg.types.items())
    for n,t in pkg.trees.items():
        if t.tag==q('styles'):
            rows[(n,'semantic styles')]=[(st.get(q('styleId')),tuple((el.tag,tuple(sorted(el.attrib.items()))) for el in st.iter() if el.tag in {q(v) for v in ('basedOn','link','b','bCs','i','iCs','vertAlign','u','vanish','strike','dstrike','smallCaps','caps')})) for st in t if st.tag in (q('style'),q('docDefaults'))]
        if t.tag == q('settings'):
            rows[(n,'math settings')]=[tuple(events(e,'markup')) for e in t.findall('{%s}mathPr'%M)]
            rows[(n,'revision settings')] = [tuple(events(e,'markup')) for e in t if e.tag in (q('trackRevisions'),q('doNotTrackMoves'),q('doNotTrackFormatting'),q('documentProtection'))]
        if any(k in pkg.types[n].lower() for k in ('commentsext','commentids','commentsids','people','commentsextensible')):
            rows[(n,'annotation metadata')]=list(events(t,'markup'))
        if t.tag == q('numbering'):
            rows[(n,'numbering')] = list(events(t,'markup'))
    return rows


def load(path):
    return snapshot(Docx(path))


def main(a,b,report):
    with outputs([report]) as (out,):
        aa,bb = load(a),load(b)
        count=0
        with out.open('x',encoding='utf-8') as f:
            for key in sorted(aa.keys()|bb.keys()):
                if key not in aa or key not in bb or aa[key]!=bb[key]:
                    count+=1
                    f.write(f'{key}: changed\n')
                    # Common prefix/suffix are usually large; avoid quadratic diff of XML token streams.
                    x,y=aa.get(key,[]),bb.get(key,[])
                    idx=next((i for i,(u,v) in enumerate(zip(x,y)) if u!=v),min(len(x),len(y)))
                    f.write(f'  first difference at {idx}; lengths {len(x)} -> {len(y)}\n  - {repr(x[idx:idx+3])[:500]}\n  + {repr(y[idx:idx+3])[:500]}\n')
            f.write(f'differing components: {count}\n')
    print(f'differing components: {count}'); return int(bool(count))


if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__)
    for name in ('a','b','report'): ap.add_argument(name)
    try: sys.exit(main(**vars(ap.parse_args())))
    except Exception as exc: print(f'REFUSED: {exc}',file=sys.stderr); sys.exit(2)
