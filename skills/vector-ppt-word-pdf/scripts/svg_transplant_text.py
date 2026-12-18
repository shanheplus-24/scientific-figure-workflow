"""Synchronize complete SVG text subtrees from COM export; keep the UI export's image bytes.
Usage: svg_transplant_text.py ui.svg com.svg NEW.svg
Requires identical non-text structure/placement. Changed bounds, reordered objects, or other
non-text differences need separate alignment, not an inferred coordinate shift.
"""
from copy import deepcopy
from pathlib import Path
import sys
from lxml import etree as E
from _cd_outputs import outputs

S = '{http://www.w3.org/2000/svg}'
HREF = ('href', '{http://www.w3.org/1999/xlink}href')


def transplant(source, donor):
    def read(data):
        return E.fromstring(data, E.XMLParser(remove_blank_text=False, resolve_entities=False, no_network=True, huge_tree=True))
    a, b = read(source), read(donor)
    def walk(x,y):
        if x.tag != y.tag:
            raise ValueError('unverified: changed element order/type')
        if x.tag == S+'text':
            if any(e.tag != S+'tspan' for node in (x,y) for e in node.iterdescendants()):
                raise ValueError('unverified: unsupported content inside text')
            new = deepcopy(y); new.tail = x.tail; x.getparent().replace(x,new)
            return
        ax, ay = dict(x.attrib), dict(y.attrib)
        if x.tag == S+'image':
            for key in HREF:
                if all(attrs.get(key,'').startswith('data:image/') for attrs in (ax,ay)):
                    del ax[key], ay[key]
        if ax != ay or len(x)!=len(y) or (x.text or '').strip() != (y.text or '').strip():
            raise ValueError(f'unverified: non-text difference at {x.tag}')
        for u,v in zip(x,y):
            if (u.tail or '').strip() != (v.tail or '').strip(): raise ValueError('non-text tail differs')
            walk(u,v)
    if a.tag != S+'svg': raise ValueError('not SVG')
    walk(a,b)
    def signature(n):
        return n.tag, sorted(n.attrib.items()), n.text, [(signature(c),c.tail) for c in n]
    if [signature(t) for t in a.iter(S+'text')] != [signature(t) for t in b.iter(S+'text')]:
        raise ValueError('text synchronization incomplete')
    return E.tostring(a,encoding='utf-8')


def main(base, com, out):
    with outputs(out) as (target,):
        target.write_bytes(transplant(Path(base).read_bytes(), Path(com).read_bytes()))
    print('All text subtrees synchronized; non-text geometry unchanged.')


if __name__=='__main__':
    main(*sys.argv[1:])
