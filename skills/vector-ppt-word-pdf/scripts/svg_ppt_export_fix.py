"""Undo two defects of PowerPoint's SVG export in the SVG pictures of a .docx, using the source .pptx.

1. Font sizes. PowerPoint writes font-size rounded to whole px (96 per inch), while it places every <text> element at
   the position its own layout gives at the true size: 7 pt (9.333 px) becomes 9 px = 6.75 pt, 8 pt becomes 11 px =
   8.25 pt, and the shrunken text leaves small gaps before the next element (e.g. before '-' or '°'). The true sizes
   are taken from the slide the SVG was exported from: every run size (a:rPr sz, scaled by normAutofit fontScale),
   and for superscript/subscript runs (baseline != 0) 2/3 of it, as PowerPoint renders them (measured on the
   exported positions). A text element whose px size is the rounding of exactly one of the slide's sizes gets that
   size; ambiguous or absent candidates are UNVERIFIED and no output is published.
2. Outlined text. Text with an outline (a:ln in the run) is exported as glyph paths without stroke-width, so the
   outline draws at the SVG default of 1 px (0.75 pt). A stroked element without stroke-width that is directly
   followed by PowerPoint's invisible text layer (fill-opacity="0") with the text of an outlined run gets the run's
   outline width (EMU / 9525 = px).

Per-glyph x lists written earlier at the rounded size (prep_word_svgs.py / svg_text_xpos.py: a list starting at 0
with one value per character, on an element positioned by its transform) are dropped from elements whose size
changes; run prep_word_svgs.py afterwards to write them at the true size. Everything else in the .docx is copied
unchanged; only the font-size / stroke-width attributes (and stale x lists) of the SVG parts change.

SVGs are matched to slides by --map: 'auto' = the n-th SVG drawing in word/document.xml comes from slide n, or a JSON
file {"word/media/image10.svg": 1, ...}. Each SVG must contain identifying multi-character text,
all its labels must match with multiplicity, and no competing slide may match equally well.
--min-overlap is retained for CLI compatibility; it cannot weaken the complete-match gate.

Usage: python svg_ppt_export_fix.py <in.docx> <deck.pptx> <out.docx> <log.txt> [--map auto|map.json]
                                    [--min-overlap 0.6]
"""
import argparse
import html
import json
import os
import re
import statistics
import sys
import zipfile
from collections import Counter
from pathlib import Path
from lxml import etree as E
from _cd_outputs import outputs
from _cd_slides import slide_order, relationships

sys.path.insert(0, str(Path(__file__).resolve().parent))
from prep_word_svgs import FontIndex, font_files, text_key  # noqa: E402

TEXT_RE = re.compile(rb'(<text\b)([^>]*)>([^<]*)</text>')
SUPER_SCALE = 2 / 3
EMU_PER_PX = 9525


# ---------------------------------------------------------------- pptx
def slide_info(p, n):
    """(sizes in pt, {outlined run text: width EMU}, all run text) of slide n and the charts it shows."""
    name=slide_order(p)[n-1] if isinstance(n,int) else n
    parts=[name]+[q for kind,q in relationships(p,name).values() if kind in ('chart','diagramDrawing')]
    sizes, outlined, texts, run_sizes = set(), {}, [], {}
    for part in parts:
        root = E.fromstring(p.read(part)); A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
        for prop in root.iter(A+'rPr', A+'endParaRPr', A+'defRPr'):
            if not prop.get('sz'): continue
            body = next((e for e in prop.iterancestors() if E.QName(e).localname in ('txBody','rich','txPr')), None)
            fit = body.find(A+'bodyPr/'+A+'normAutofit') if body is not None else None
            scale = int(fit.get('fontScale','100000')) / 100000 if fit is not None else 1.
            sizes.add(round(int(prop.get('sz'))/100 * scale * (SUPER_SCALE if int(prop.get('baseline','0')) else 1),6))
        for t in root.iter(A+'t'):
            value = t.text or ''; texts.append(value)
            pr=t.getparent().find(A+'rPr'); body=next((el for el in t.iterancestors() if E.QName(el).localname in ('txBody','rich','txPr')),None)
            fit=body.find(A+'bodyPr/'+A+'normAutofit') if body is not None else None
            scale=int(fit.get('fontScale','100000'))/100000 if fit is not None else 1.
            pt=(int(pr.get('sz'))/100*scale*(SUPER_SCALE if int(pr.get('baseline','0')) else 1)) if pr is not None and pr.get('sz') else None
            run_sizes.setdefault(value.strip(),set()).add(pt)
            ln = t.getparent().find(A+'rPr/'+A+'ln')
            if ln is not None and ln.get('w') and value.strip():
                w = int(ln.get('w')); key = value.strip()
                if outlined.setdefault(key,w) != w: raise ValueError(f'UNVERIFIED conflicting outline widths: {key}')
    return sizes, outlined, '\n'.join(texts), run_sizes


# ---------------------------------------------------------------- svg
def fmt(v):
    return f"{v:.4f}".rstrip("0").rstrip(".")


def visible_elements(svg, fonts):
    """[(match, x, y, px, text, advance in em or None)] of visible text positioned by translate."""
    out = []
    for m in TEXT_RE.finditer(svg):
        attrs = m.group(2)
        if b'fill-opacity="0"' in attrs:
            continue
        fs = re.search(rb'\bfont-size="([0-9.]+)"', attrs)
        tr = re.search(rb'transform="translate\(([-\d.]+)[ ,]+([-\d.]+)\)"', attrs)
        if not fs:
            continue
        text = html.unescape(m.group(3).decode("utf-8"))
        r = fonts.resolve(*text_key(attrs))
        adv = None
        if r and text and all(ord(c) in r[1] for c in text):
            adv = sum(r[2][r[1][ord(c)]][0] for c in text) / r[3]
        out.append((m, float(tr.group(1)) if tr else None, float(tr.group(2)) if tr else None,
                    float(fs.group(1)), text, adv))
    return out


def gaps(els, size_of):
    """|gap| in px between each element's end and the next element's start on the same line (adjacent only)."""
    res = []
    for a, b in zip(els, els[1:]):
        if None in (a[1], b[1], a[5]) or a[2] != b[2]:
            continue
        w = a[5] * size_of(a)
        d = b[1] - a[1]
        if 0 < d < w + 0.5 * size_of(a):
            res.append(abs(d - w))
    return res


def fix_svg(svg, sizes_pt, outlined, fonts, counts, notes, name, run_sizes=None):
    root = E.fromstring(svg, E.XMLParser(huge_tree=True)); S = '{http://www.w3.org/2000/svg}'
    if root.tag != S+'svg' or any(t.tag==S+'style' or t.get('class') or t.get('style') for t in root.iter()) or any(len(t) or t.prefix or (t.text and not t.get('font-size')) for t in root.iter(S+'text')):
        raise ValueError(f'UNVERIFIED {name}: unsupported nested/prefixed/inherited SVG text')
    svg = E.tostring(root,encoding='utf-8')
    if len(list(root.iter(S+'text'))) != len(list(TEXT_RE.finditer(svg))): raise ValueError('UNVERIFIED text enumeration')
    els = visible_elements(svg, fonts)
    if len(els) != sum(t.get('fill-opacity')!='0' for t in root.iter(S+'text')):
        raise ValueError('UNVERIFIED text size units')
    cand_px = sorted({s * 4 / 3 for s in sizes_pt})
    new_size = {}
    for i, (m, x, y, px, text, adv) in enumerate(els):
        candidates=cand_px
        if run_sizes is not None:
            actual=run_sizes.get(text.strip(),set())
            if not actual or None in actual:
                notes.append(f'{name}: {text!r}: no verified explicit run size'); continue
            candidates=[v*4/3 for v in actual]
        c = [v for v in candidates if abs(v - px) <= 0.5 + 1e-6]
        if not c:
            counts["text: no slide size rounds to its px (left)"] += 1
            notes.append(f"{name}: {text[:30]!r} {px} px: no candidate")
            continue
        if len(c) > 1:
            counts['text: ambiguous slide sizes'] += 1
            notes.append(f'{name}: {text!r} {px} px: ambiguous candidates {c}')
            continue
        if abs(c[0] - px) > 1e-4:
            new_size[m.start()] = c[0]
    before = gaps(els, lambda e: e[3])
    after = gaps(els, lambda e: new_size.get(e[0].start(), e[3]))

    def sub_text(m):
        attrs = m.group(2)
        v = new_size.get(m.start())
        if v is None:
            return m.group(0)
        old = re.search(rb'\bfont-size="([0-9.]+)"', attrs).group(1).decode()
        counts[f"font-size {old} -> {fmt(v)} px"] += 1
        attrs = re.sub(rb'(\bfont-size=")[0-9.]+(")', b"\\g<1>" + fmt(v).encode() + b"\\g<2>", attrs, count=1)
        xm = re.search(rb'\sx="([^"]*)"', attrs)
        text = html.unescape(m.group(3).decode("utf-8"))
        if xm and len(re.split(rb'[\s,]+',xm[1].strip()))>1:
            vals=[float(n) for n in re.split(rb'[\s,]+',xm[1].strip())]
            if len(vals)==len(text) and vals[0]==0 and b'transform=' in attrs and not re.search(rb'\sy="',attrs):
                attrs=attrs.replace(xm[0],b'',1); counts['x list at the old size dropped']+=1
            else:
                notes.append(f'{name}: {text!r}: cannot distinguish deliberate x positions from stale advances')
        return m.group(1) + attrs + b">" + m.group(3) + b"</text>"

    svg = TEXT_RE.sub(sub_text, svg)

    # Link the search layer to its immediate geometry sibling in the same group.
    # Whitespace and attribute order are immaterial; do not guess across wrappers.
    root=E.fromstring(svg,E.XMLParser(huge_tree=True)); geom={S+t for t in ('path','polygon','polyline','rect')}
    for layer in root.iter(S+'text'):
        if layer.get('fill-opacity')!='0': continue
        label=(layer.text or '').strip(); w=outlined.get(label); shape=layer.getprevious()
        if w is None or shape is None or shape.tag not in geom or shape.get('stroke') in (None,'none') or 'transform' in shape.attrib:
            notes.append(f'{name}: unverified outline binding for {label!r}'); continue
        if shape.get('stroke-width') is None:
            shape.set('stroke-width',fmt(w/EMU_PER_PX)); counts[f'outline width set: {label!r} {fmt(w/EMU_PER_PX)} px']+=1
    # A remaining stroked shape without an explicit or inherited width might be
    # another glyph path from a multi-contour outline. Never declare it fixed.
    for shape in root.iter(*geom):
        chain=[shape,*shape.iterancestors()]
        stroke=next((e.get('stroke') for e in chain if e.get('stroke') is not None),None)
        if stroke not in (None,'none') and not any(e.get('stroke-width') for e in chain):
            notes.append(f'{name}: stroked geometry still lacks a width')
    return E.tostring(root,encoding='utf-8'), before, after


def text_overlap(svg, slide_text):
    root = E.fromstring(svg, E.XMLParser(huge_tree=True))
    words = [''.join(e.itertext()).strip() for e in root.iter('{http://www.w3.org/2000/svg}text')]
    words = sorted(filter(None,words), key=len, reverse=True)
    if not words or len(words[0]) < 2: return 0.0  # no identifying evidence
    # An axis label 'AB' must not identify a slide merely containing 'TABLE'.
    # Only whole source runs count. Split/merged labels without exact evidence
    # require a separate verified mapping; never consume arbitrary substrings.
    remaining=Counter(s.strip() for s in slide_text.splitlines() if s.strip())
    hits=sum((Counter(words)&remaining).values())
    return hits/len(words)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src"), ap.add_argument("pptx"), ap.add_argument("dst"), ap.add_argument("log")
    ap.add_argument("--map", default="auto")
    ap.add_argument("--min-overlap", type=float, default=0.6)
    a = ap.parse_args()
    with outputs(a.dst,a.log) as (dst,log), zipfile.ZipFile(a.pptx) as p, zipfile.ZipFile(a.src) as zin:
        run(a,p,zin,dst,log)


def run(a,p,zin,dst,log):
    fonts = FontIndex(font_files([]))
    for z in (p,zin):
        if len(z.namelist())!=len(set(z.namelist())): raise ValueError('duplicate package parts')
    if a.map == "auto":
        doc = E.fromstring(zin.read('word/document.xml'))
        rels = {r.get('Id'):r.get('Target') for r in E.fromstring(zin.read('word/_rels/document.xml.rels')) if r.get('TargetMode') != 'External'}
        order = []
        for el in doc.iter('{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip'):
            rid = el.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
            mpath = os.path.normpath(os.path.join("word", rels[rid])).replace("\\", "/")
            if mpath not in order:
                order.append(mpath)
        mapping = {m: i for i, m in enumerate(order, 1)}
    else:
        mapping = json.loads(Path(a.map).read_text(encoding="utf-8"))
    slides={i:slide_info(p,part) for i,part in enumerate(slide_order(p),1)}
    media = {n for n in zin.namelist() if n.startswith('word/media/') and n.lower().endswith('.svg')}
    if not mapping or set(mapping)!=media or not set(mapping.values())<=slides.keys():
        raise ValueError('UNVERIFIED: incomplete SVG/slide map')
    counts, notes, rows = Counter(), [], []
    all_before, all_after = [], []
    with zipfile.ZipFile(dst, "x", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in mapping:
                n = mapping[item.filename]
                sizes, outlined, slide_text, run_sizes = slides[n]
                ov = text_overlap(data, slide_text)
                rivals = [j for j,s in slides.items() if j!=n and text_overlap(data,s[2])>=ov]
                if ov != 1 or ov<a.min_overlap or rivals:
                    raise ValueError(f'UNVERIFIED {item.filename} vs slide {n}: overlap {ov:.2f}, competing slides {rivals}')
                c0 = sum(counts.values())
                data, before, after = fix_svg(data, sizes, outlined, fonts, counts, notes, item.filename, run_sizes)
                all_before += before
                all_after += after
                rows.append(f"{item.filename} <- slide {n}: text overlap {ov:.2f}, sizes {sorted(sizes)}, "
                            f"outlined {outlined or '-'}, changes {sum(counts.values()) - c0}")
            zout.writestr(item, data)

    def stat(g):
        return (f"pairs {len(g)}, median |gap| {statistics.median(g):.3f} px, > 0.2 px: {sum(v > 0.2 for v in g)}"
                if g else "no pairs")

    lines = [f"in  {a.src}", f"pptx {a.pptx}", f"out {a.dst}", f"svg parts matched: {len(rows)}"]
    lines += [f"{k}: {v}" for k, v in sorted(counts.items())]
    lines += [f"adjacent text gaps before: {stat(all_before)}", f"adjacent text gaps after:  {stat(all_after)}"]
    lines += ["per figure:"] + [f"  {r}" for r in rows]
    lines += ["left unchanged:"] + ([f"  {x}" for x in notes] or ["  none"])
    log.write_text("\n".join(lines) + "\n", encoding="utf-8")
    if notes:
        raise ValueError('UNVERIFIED: '+ '; '.join(notes[:20]))
    print("\n".join(lines[:4 + len(counts) + 2]))


if __name__ == "__main__":
    main()
