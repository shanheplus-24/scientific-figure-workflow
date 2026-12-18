"""Prepare the SVG pictures inside a .docx for Word's own PDF export (ExportAsFixedFormat).

Word converts every SVG into its own drawing primitives before writing the PDF, and that conversion
  * rounds the advance of every glyph of a <text> element (letters drift by up to ~0.5 pt within a label);
  * draws every stroke thinner than ~0.872 pt *at the SVG's declared size* as 0.872 pt, snaps coordinates to a
    coarse grid (~0.4 pt) and flattens curves coarsely.
This script, working on the zip parts only (every other part is copied byte for byte), therefore
  1. gives each visible <text> an explicit per-glyph x list from the advance widths of the installed font
     (TrueType or CFF; resolved from the Windows font registry, HKLM and HKCU, plus --font-dir);
  2. sets the font of invisible <text> (fill-opacity="0": PowerPoint's searchable layer over outlined text, always
     written in Arial) to the figure's main font, so no extra font is embedded;
  3. declares the root width/height as k x the picture's size on the page (wp:extent; viewBox unchanged), so the
     stroke floor becomes 0.872/k pt and the grid error shrinks k times. Idempotent: computed from the extent;
  4. Word also rounds every font-size to a whole unit of the text's own coordinate system (9.333 px = 7 pt is drawn
     at 9 px = 6.75 pt). A text element whose size is not a whole number is drawn in units 1/m as large
     (font-size and x list times m, transform + scale(1/m)), with the smallest m (2-12) that makes size x m whole
     (within 0.005 px) and keeps it <= 160 units: Word turns text into outlines when the local size gets very large
     (933 units did, 96 did not). Explicit x positions are preserved, and a scalar or partial list is completed.
  5. Word turns rotated text into outlines unless the rotation is exactly a multiple of 90 degrees. PowerPoint
     writes -90 degrees as matrix(-1.83697e-16 -1 1 -1.83697e-16 ...): the tiny cosine is enough for Word to
     outline the y-axis titles. Matrix entries below 1e-9 in magnitude are therefore written as 0 in every
     transform. Text at other angles (e.g. -48 degrees) is always outlined by Word; nothing in the SVG changes that.
It also reports characters the resolved font lacks (Word will substitute another font for them).

Usage: python prep_word_svgs.py <in.docx> <out.docx> <log.txt> [--k 8] [--font-dir DIR ...]
                                [--invisible-family auto|NAME] [--no-xpos] [--no-text-scale]
"""
import argparse
import html
import os
import re
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

import logging
import math
import posixpath
from lxml import etree as E
from _cd_outputs import outputs

from fontTools.ttLib import TTCollection, TTFont

logging.getLogger("fontTools").setLevel(logging.ERROR)  # timestamp warnings of some font files

TEXT_RE = re.compile(rb'(<text\b)([^>]*\bfont-size="([0-9.]+)"[^>]*)>([^<]*)</text>')
EMU_PER_PX = 9525  # 914400 EMU per inch / 96 px per inch
UNIT_PX = {"": 1.0, "px": 1.0, "pt": 96 / 72, "mm": 96 / 25.4, "cm": 96 / 2.54, "in": 96.0}


# ---------------------------------------------------------------- fonts
def font_files(extra_dirs):
    files = []
    try:
        import winreg
        key = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"
        bases = {winreg.HKEY_LOCAL_MACHINE: Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
                 winreg.HKEY_CURRENT_USER: Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft/Windows/Fonts"}
        for hive, base in bases.items():
            try:
                k = winreg.OpenKey(hive, key)
            except OSError:
                continue
            i = 0
            while True:
                try:
                    _, val, _ = winreg.EnumValue(k, i)
                except OSError:
                    break
                i += 1
                if not isinstance(val, str):
                    continue
                p = Path(val) if os.path.isabs(val) else base / val
                files.append(p)
    except ImportError:
        pass
    for d in extra_dirs:
        files += [p for p in Path(d).rglob("*") if p.suffix.lower() in (".ttf", ".otf", ".ttc")]
    seen, out = set(), []
    for p in files:
        if p.suffix.lower() in (".ttf", ".otf", ".ttc") and p.exists() and str(p).lower() not in seen:
            seen.add(str(p).lower())
            out.append(p)
    return out


class FontIndex:
    """(family, bold, italic) -> (label, cmap, advances, upm), matched like GDI: legacy family name (name ID 1) with
    its four styles (ID 2) first, then the typographic family (ID 16) by nearest weight."""

    def __init__(self, files):
        self.faces = []
        for p in files:
            try:
                fonts = TTCollection(p, lazy=True).fonts if p.suffix.lower() == ".ttc" else [TTFont(p, lazy=True)]
            except Exception:  # noqa: BLE001
                continue
            for i, f in enumerate(fonts):
                try:
                    n = f["name"]
                    fam1 = n.getDebugName(1) or ""
                    sub2 = (n.getDebugName(2) or "").lower()
                    fam16 = n.getDebugName(16) or fam1
                    wt = f["OS/2"].usWeightClass if "OS/2" in f else 400
                    ital = bool(f["head"].macStyle & 2) or "italic" in sub2
                    tt = "glyf" in f
                except Exception:  # noqa: BLE001
                    continue
                self.faces.append(dict(path=p, index=i, fam1=fam1, sub2=sub2, fam16=fam16, wt=wt, ital=ital, tt=tt))
            for f in fonts:
                f.close()
        self.cache = {}

    def resolve(self, family, bold, italic):
        key = (family, bold, italic)
        if key in self.cache:
            return self.cache[key]
        fam = family.lower()
        pick = None
        legacy = [f for f in self.faces if f["fam1"].lower() == fam]
        if legacy:
            want = [("bold" if bold else "regular", italic), ("regular", italic), ("regular", False)]
            for style, it in want:
                c = [f for f in legacy if (("bold" in f["sub2"]) == (style == "bold")) and f["ital"] == it]
                if c:
                    pick = sorted(c, key=lambda f: not f["tt"])[0]
                    break
        if pick is None:
            typo = [f for f in self.faces if f["fam16"].lower() == fam]
            if typo:
                target = 700 if bold else 400
                pick = sorted(typo, key=lambda f: (f["ital"] != italic, abs(f["wt"] - target), not f["tt"]))[0]
        res = None
        if pick is not None:
            p = pick["path"]
            with TTFont(p, fontNumber=pick['index']) as f:
                res = (f"{p.name}#{pick['index']}" if p.suffix.lower() == '.ttc' else p.name,
                       f.getBestCmap(), f['hmtx'].metrics, f['head'].unitsPerEm, pick['wt'], pick['ital'])
        self.cache[key] = res
        return res


def text_key(attrs):
    fam = re.search(rb'font-family="([^",]*)', attrs)
    family = fam.group(1).decode().strip().strip("'\"") if fam else ""
    weight = re.search(rb'font-weight="(\w+)"', attrs)
    w = weight.group(1).decode() if weight else "400"
    bold = w == "bold" or (w.isdigit() and int(w) >= 600)
    italic = b'font-style="italic"' in attrs or b'font-style="oblique"' in attrs
    return family, bold, italic


# ---------------------------------------------------------------- per SVG
def text_scale(size, tol=0.005, max_local=160):
    """Smallest m (1-12) with size x m whole within tol and size x m <= max_local; 1 if there is none."""
    for m in range(1, 13):
        v = size * m
        if v > max_local:
            break
        if abs(v - round(v)) <= tol:
            return m
    return 1


def prep_svg(svg, fonts, counts, missing, name, xpos, inv_family, k, extent_px, text_scale_on=True):
    root = E.fromstring(svg, E.XMLParser(resolve_entities=False, huge_tree=True))
    S = '{http://www.w3.org/2000/svg}'
    if root.tag != S+'svg' or root.prefix or root.xpath('.//*[local-name()="style"]'):
        raise ValueError(f'UNVERIFIED {name}: unsupported SVG namespace/CSS')
    for t in root.iter(S+'text'):
        if (len(t) or t.prefix or not t.get('font-family') or not re.fullmatch(r'\d+(?:\.\d+)?', t.get('font-size',''))
                or any(key in el.attrib for el in [t,*t.iterancestors()] for key in
                       ('style','class','dx','dy','rotate','textLength','letter-spacing','word-spacing','writing-mode','text-anchor','direction'))):
            raise ValueError(f'UNVERIFIED {name}: nested, inherited, styled or positioned text not supported')
    svg = E.tostring(root, encoding='utf-8')
    if len(list(root.iter(S+'text'))) != len(list(TEXT_RE.finditer(svg))):
        raise ValueError(f'UNVERIFIED {name}: text enumeration mismatch')
    # 2. invisible text -> the most common visible family whose installed face has the same weight and style
    visible = Counter(m.group(1) for t in TEXT_RE.finditer(svg) if b'fill-opacity="0"' not in t.group(2)
                      for m in [re.search(rb'font-family="([^"]*)"', t.group(2))] if m)

    def main_family(bold, italic):
        if inv_family != "auto":
            return inv_family.encode()
        for fam, _ in visible.most_common():
            r = fonts.resolve(fam.split(b",")[0].decode().strip(), bold, italic)
            if r and abs(r[4] - (700 if bold else 400)) <= 100 and r[5] == italic:
                return fam
        return visible.most_common(1)[0][0] if visible else None

    def fix_invisible(m):
        attrs = m.group(2)
        main = main_family(*text_key(attrs)[1:]) if b'fill-opacity="0"' in attrs else None
        if main is None:
            return m.group(0)
        cur = re.search(rb'font-family="([^"]*)"', attrs)
        if cur and cur.group(1).split(b",")[0] != main.split(b",")[0]:
            counts[f"invisible text: {cur.group(1).split(b',')[0].decode()} -> {main.split(b',')[0].decode()}"] += 1
            attrs = attrs.replace(cur.group(0), b'font-family="' + main + b'"')
        return m.group(1) + attrs + b">" + m.group(4) + b"</text>"

    svg = TEXT_RE.sub(fix_invisible, svg)

    # 5. near-zero matrix entries (float noise of 90/180/270 degree rotations) -> 0
    def snap(mx):
        vals = re.split(rb"([\s,]+)", mx.group(2))
        hit = False
        for i in range(0, len(vals), 2):
            try:
                v = float(vals[i])
            except ValueError:
                continue
            if v != 0 and abs(v) < 1e-9:
                vals[i], hit = b"0", True
        if hit:
            counts["transform: near-zero matrix entries set to 0"] += 1
        return mx.group(1) + b"".join(vals) + mx.group(3)

    svg = re.sub(rb'(\s(?:transform|gradientTransform|patternTransform)=")([^"]*)(")',
                 lambda a: a.group(1) + re.sub(rb"(matrix\()([^)]*)(\))", snap, a.group(2)) + a.group(3), svg)

    # 1. per-glyph x
    def add_x(m):
        attrs, size, raw = m.group(2), float(m.group(3)), m.group(4)
        text = html.unescape(raw.decode("utf-8"))
        family, bold, italic = text_key(attrs)
        res = fonts.resolve(family, bold, italic)
        if res is None:
            counts[f"font not installed: {family}{' bold' if bold else ''}{' italic' if italic else ''}"] += 1
            return m.group(0)
        label, cmap, hmtx, upm = res[:4]
        gaps = [ch for ch in text if ord(ch) not in cmap and not ch.isspace()]
        if gaps and b'fill-opacity="0"' not in attrs:
            for ch in gaps:
                missing[(name, family, f"U+{ord(ch):04X} {ch}")] += 1
        if not xpos or not text.strip():
            return m.group(0)
        oldx = re.search(rb'\sx="([^"]*)"', attrs)
        values = [float(v) for v in re.split(rb'[\s,]+', oldx[1].strip())] if oldx else []
        if len(values) > len(text) or not all(map(math.isfinite, values)):
            raise ValueError(f'UNVERIFIED {name}: invalid x list')
        if any(ord(ch) not in cmap for ch in text):
            counts[f"x: skipped (character missing in {label})"] += 1
            return m.group(0)
        mult = text_scale(size) if text_scale_on else 1
        if len(values) == len(text) and mult == 1:
            return m.group(0)
        if oldx:
            attrs = attrs.replace(oldx[0], b'', 1)
        if mult > 1:
            if b'transform=' not in attrs:
                attrs += b' transform=""'
            def scale_y(match):
                return b' y="' + b' '.join(format(float(v)*mult, '.12g').encode() for v in re.split(rb'[\s,]+', match[1].strip())) + b'"'
            attrs = re.sub(rb'\sy="([^"]+)"', scale_y, attrs)
        local = size
        if mult > 1:
            local = round(size * mult)  # whole by construction (the attribute itself may be rounded to 4 decimals)
            counts[f"text drawn at 1/{mult} scale (font-size {size:g} -> {local})"] += 1
            attrs = re.sub(rb'(\bfont-size=")[0-9.]+(")', b"\\g<1>" + str(local).encode() + b"\\g<2>", attrs, count=1)
            attrs = re.sub(rb'(\btransform="[^"]*)(")', b"\\g<1> scale(" + f"{1 / mult:.9f}".rstrip("0").encode()
                           + b")\\g<2>", attrs, count=1)
        elif text_scale_on and abs(size - round(size)) > 0.005:
            counts[f"text size {size:g} kept (no scale 2-12 makes it whole within 160 units)"] += 1
        xs, x = [], 0.0
        for i, ch in enumerate(text):
            if i < len(values):
                x = values[i] * mult
            xs.append(x)
            x += hmtx[cmap[ord(ch)]][0] * local / upm
        counts[f"x added: {label}"] += 1
        xattr = " ".join(f"{v:.4f}".rstrip("0").rstrip(".") for v in xs)
        return m.group(1) + attrs + f' x="{xattr}"'.encode() + b">" + raw + b"</text>"

    svg = TEXT_RE.sub(add_x, svg)

    # 3. declared size = k x extent (viewBox kept; added from the old size if missing)
    if k and extent_px:
        head_end = svg.index(b">", svg.index(b"<svg")) + 1
        head = svg[:head_end].decode("utf-8")
        if "viewBox" not in head:
            def px(attr):
                v = re.search(rf'\s{attr}="([\d.]+)([a-z]*)"', head)
                return float(v.group(1)) * UNIT_PX[v.group(2)]
            head = head[:-1] + f' viewBox="0 0 {px("width"):g} {px("height"):g}">'
            counts["viewBox added"] += 1
        w, h = (f"{k * v:.4f}".rstrip("0").rstrip(".") for v in extent_px)
        new = re.sub(r'(\swidth=")[^"]*(")', rf"\g<1>{w}\g<2>", head, count=1)
        new = re.sub(r'(\sheight=")[^"]*(")', rf"\g<1>{h}\g<2>", new, count=1)
        if new != head:
            counts[f"root size set to {k} x extent"] += 1
        svg = new.encode("utf-8") + svg[head_end:]
    return svg


# ---------------------------------------------------------------- docx
def svg_extents(z):
    """media path -> (width px, height px) from the wp:extent of the drawing that shows it."""
    out, warn = {}, []
    for part in z.namelist():
        if not (part.startswith("word/") and part.endswith(".xml")) or "/_rels/" in part:
            continue
        rels_name = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part)+'.rels')
        if rels_name not in z.namelist():
            continue
        xml = z.read(part).decode("utf-8")
        if "svgBlip" not in xml:
            continue
        rels = {r.get('Id'):r.get('Target') for r in E.fromstring(z.read(rels_name)) if r.get('TargetMode') != 'External'}
        for s in E.fromstring(z.read(part)).iter('{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip'):
            frame = next((el for el in s.iterancestors() if el.tag in ('{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}inline','{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}anchor')), None)
            e = frame.find('{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent') if frame is not None else None
            if e is None:
                warn.append(f'{part}: SVG without drawing extent'); continue
            target = rels[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')]
            media = posixpath.normpath(posixpath.join(posixpath.dirname(part),target)).lstrip('/')
            size = (int(e.get('cx')) / EMU_PER_PX, int(e.get('cy')) / EMU_PER_PX)
            if min(size) <= 0: raise ValueError('nonpositive drawing extent')
            if media in out and out[media] != size:
                warn.append(f"{media} shown at two sizes {out[media]} and {size}; the first is used")
                continue
            out[media] = size
    return out, warn


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src"), ap.add_argument("dst"), ap.add_argument("log")
    ap.add_argument("--k", type=float, default=8)
    ap.add_argument("--font-dir", action="append", default=[])
    ap.add_argument("--invisible-family", default="auto")
    ap.add_argument("--no-xpos", action="store_true")
    ap.add_argument("--no-text-scale", action="store_true")
    a = ap.parse_args()
    if not math.isfinite(a.k) or a.k <= 0:
        ap.error('k must be positive and finite')
    with outputs(a.dst,a.log) as (dst,log):
        prepare(a,dst,log)


def prepare(a,dst,log):
    fonts = FontIndex(font_files(a.font_dir))
    counts, missing, changed = Counter(), Counter(), []
    with zipfile.ZipFile(a.src) as zin:
        extents, warn = svg_extents(zin)
        if len(zin.namelist()) != len(set(zin.namelist())): raise ValueError('duplicate package parts')
        with zipfile.ZipFile(dst, "x", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("word/media/") and item.filename.endswith(".svg"):
                    counts["svg parts"] += 1
                    counts["text elements"] += len(re.findall(rb"<text\b", data))
                    if item.filename not in extents:
                        counts["svg parts without a drawing extent (size unchanged)"] += 1
                    new = prep_svg(data, fonts, counts, missing, item.filename, not a.no_xpos,
                                   a.invisible_family, a.k, extents.get(item.filename),
                                   not a.no_text_scale)
                    if new != data:
                        changed.append(item.filename)
                        data = new
                zout.writestr(item, data)
    lines = [f"in  {a.src}", f"out {a.dst}", f"k {a.k}", f"svg parts changed: {len(changed)}"]
    lines += [f"{k}: {v}" for k, v in sorted(counts.items())]
    lines += ["fonts resolved:"] + [f"  {fam}{' bold' if b else ''}{' italic' if i else ''} -> {r[0] if r else None}"
                                    for (fam, b, i), r in sorted(fonts.cache.items())]
    lines += ["characters missing in the resolved font (Word substitutes another font):"]
    lines += [f"  {p}: {fam}: {c} x{n}" for (p, fam, c), n in sorted(missing.items())] or ["  none"]
    lines += warn
    log.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n".join(lines))
    if (warn or missing or not counts['svg parts'] or any(key.startswith(('font not installed','x: skipped (character','text size','svg parts without')) for key in counts)):
        raise ValueError('UNVERIFIED: unresolved preprocessing; no output published')


if __name__ == "__main__":
    main()
