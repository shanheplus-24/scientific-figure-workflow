"""Audit DrawingML text in slide, chart and diagram parts, including attributed a:t.
Usage: pptx_font_coverage.py deck.pptx [--font-dir DIR] [--slides 1,5]
Unresolved theme/master/script-specific font selection is not a coverage pass.
Slide numbers are in presentation order; explicitly themed Latin selectors follow the slide's layout/master.
"""
import argparse
import re
import unicodedata
import zipfile
from collections import Counter
from lxml import etree as E
from prep_word_svgs import FontIndex, font_files
from _cd_slides import slide_order, relationships, theme_faces

A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'


def selections(root,theme=None):
    for t in root.iter(A+'t'):
        text = t.text or ''
        if not text:
            continue
        run = t.getparent()
        if run.tag not in (A+'r', A+'fld'):
            yield text, None, False, False
            continue
        p = run.getparent()
        props = p.find(A+'pPr')
        lvl = int(props.get('lvl', '0')) if props is not None else 0
        defaults = [run.find(A+'rPr'), p.find(A+'pPr/'+A+'defRPr'),
                    p.getparent().find(A+'lstStyle/'+A+f'lvl{lvl+1}pPr/'+A+'defRPr') if p.getparent() is not None else None]
        def attr(key, default=None):
            return next((r.get(key) for r in defaults if r is not None and key in r.attrib), default)
        def face(tag):
            return next((r.find(A+tag).get('typeface') for r in defaults if r is not None and r.find(A+tag) is not None), None)
        latin = face('latin'); latin=(theme or {}).get(latin,latin)
        specific = {f for k in ('ea','cs','sym') if (f := face(k)) and f != latin}
        for ch in text:
            # Without Office's script/font-selection algorithm, do not infer a Latin face for these runs.
            special=(unicodedata.east_asian_width(ch) in ('W','F') or unicodedata.bidirectional(ch) in ('AL','R','AN'))
            unresolved = (not latin or latin.startswith('+') or (ord(ch)>127 and specific)
                          or (special and any(face(tag)!=latin for tag in ('ea','cs'))))
            yield ch, None if unresolved else latin, attr('b') in ('1','true'), attr('i') in ('1','true')


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('pptx'); ap.add_argument('--font-dir', action='append', default=[]); ap.add_argument('--slides', default='')
    a = ap.parse_args(); only = {int(n) for n in a.slides.split(',') if n}
    index = FontIndex(font_files(a.font_dir)); used, missing, unknown = Counter(), Counter(), Counter()
    seen = set()
    with zipfile.ZipFile(a.pptx) as z:
        slides=slide_order(z); parts={}
        for n,part in enumerate(slides,1):
            if only and n not in only: continue
            seen.add(n); parts[part]=theme_faces(z,part)
            for kind,target in relationships(z,part).values():
                if kind in ('chart','diagramDrawing'): parts.setdefault(target,{})
        if not only:
            for part in z.namelist():
                if re.fullmatch(r'ppt/(charts/chart|diagrams/drawing)\d+\.xml',part): parts.setdefault(part,{})
        for part,theme in parts.items():
            root = E.fromstring(z.read(part))
            for txt, family, bold, italic in selections(root,theme):
                used[family,bold,italic] += len(txt)
                resolved = index.resolve(family,bold,italic) if family else None
                if not resolved or not resolved[1]:
                    unknown[part,family or 'inherited/theme/script selection'] += len(txt); continue
                for ch in txt:
                    if ch not in '\r\n\t' and ord(ch) not in resolved[1]: missing[part,family,f'U+{ord(ch):04X}'] += 1
    print('faces used (characters):', dict(used)); print('missing glyphs:', dict(missing) or 'none')
    if unknown or not used or only-seen:
        print('UNVERIFIED: unresolved faces, no text, or unknown slide:', dict(unknown), sorted(only-seen)); return 2
    return int(bool(missing))


if __name__=='__main__':
    raise SystemExit(main())
