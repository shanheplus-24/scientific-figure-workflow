"""Shared PPTX model for the layout scripts: shapes in slide coordinates, geometry, text runs, PowerPoint-like text
metrics and the edit primitives (move, re-box, line width, path points). Not a command-line script.

Facts this module relies on (measured with PowerPoint 365 on 2026-12-10):
  * a group whose ext differs from chExt scales the position and size of its children, but NOT their font size and
    NOT their line width (both render at the stored value);
  * a single-spaced line box is 1.2 x the font size for every font tried (Graphik, Graphik Semibold, Arial), and the
    baseline lies 1.2 x winAscent / (winAscent + winDescent) below the top of the line box (0.98 em for Graphik and
    Arial); anchor t / ctr / b places the block of line boxes inside the insets.
Units: EMU everywhere (914400 per inch, 12700 per pt, 360000 per cm) unless a name says pt or cm.
"""
import copy
import hashlib
import json
import math
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

SCRIPTS = Path(__file__).resolve().parent.parent
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))
from house_profile import load_profile  # noqa: E402,F401  (re-exported for the step scripts)

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}
A = "{%s}" % NS["a"]
P = "{%s}" % NS["p"]
R = "{%s}" % NS["r"]
EMU_PT = 12700
EMU_CM = 360000
LINE_BOX_EM = 1.2
SCRIPT_SCALE = 2 / 3           # superscript / subscript drawn at about 2/3 of the run size
LEAF = ("sp", "cxnSp", "pic")


def local(el):
    return etree.QName(el).localname


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def pt(emu):
    return emu / EMU_PT


def cm(emu):
    return emu / EMU_CM


# ---------------------------------------------------------------- affine transforms (x' = a x + b y + c, y' = d x + e y + f)
class Affine:
    __slots__ = ("a", "b", "c", "d", "e", "f")

    def __init__(self, a=1.0, b=0.0, c=0.0, d=0.0, e=1.0, f=0.0):
        self.a, self.b, self.c, self.d, self.e, self.f = a, b, c, d, e, f

    def __mul__(self, o):  # self after o
        return Affine(self.a * o.a + self.b * o.d, self.a * o.b + self.b * o.e, self.a * o.c + self.b * o.f + self.c,
                      self.d * o.a + self.e * o.d, self.d * o.b + self.e * o.e, self.d * o.c + self.e * o.f + self.f)

    def __call__(self, x, y):
        return self.a * x + self.b * y + self.c, self.d * x + self.e * y + self.f

    def vec(self, x, y):
        return self.a * x + self.b * y, self.d * x + self.e * y

    def inv(self):
        det = self.a * self.e - self.b * self.d
        if abs(det) < 1e-18:
            raise ValueError("singular transform")
        a, b, d, e = self.e / det, -self.b / det, -self.d / det, self.a / det
        return Affine(a, b, -(a * self.c + b * self.f), d, e, -(d * self.c + e * self.f))

    def axis_aligned(self, tol=1e-9):
        return abs(self.b) < tol and abs(self.d) < tol

    @staticmethod
    def translate(x, y):
        return Affine(1, 0, x, 0, 1, y)

    @staticmethod
    def scale(sx, sy):
        return Affine(sx, 0, 0, 0, sy, 0)

    @staticmethod
    def rotate_about(deg, cx, cy):
        t = math.radians(deg)
        c, s = math.cos(t), math.sin(t)
        for v in (c, s):
            pass
        c = 0.0 if abs(c) < 1e-12 else c
        s = 0.0 if abs(s) < 1e-12 else s
        return Affine.translate(cx, cy) * Affine(c, -s, 0, s, c, 0) * Affine.translate(-cx, -cy)


def xfrm_of(el):
    tag = local(el)
    if tag == "grpSp":
        return el.find("p:grpSpPr/a:xfrm", NS)
    if tag == "graphicFrame":
        return el.find("p:xfrm", NS)
    return el.find("p:spPr/a:xfrm", NS)


def _flip_rot(T, x, y, w, h, xf):
    cx, cy = x + w / 2, y + h / 2
    if xf.get("flipH") in ("1", "true"):
        T = Affine.translate(cx, cy) * Affine.scale(-1, 1) * Affine.translate(-cx, -cy) * T
    if xf.get("flipV") in ("1", "true"):
        T = Affine.translate(cx, cy) * Affine.scale(1, -1) * Affine.translate(-cx, -cy) * T
    rot = int(xf.get("rot", "0")) / 60000.0
    if rot:
        T = Affine.rotate_about(rot, cx, cy) * T
    return T


def group_child_transform(g):
    """child space of group g -> parent space."""
    xf = g.find("p:grpSpPr/a:xfrm", NS)
    if xf is None or xf.find("a:off", NS) is None:
        return Affine()
    off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
    choff, chext = xf.find("a:chOff", NS), xf.find("a:chExt", NS)
    x, y, w, h = int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))
    cx0, cy0 = (int(choff.get("x")), int(choff.get("y"))) if choff is not None else (x, y)
    cw, ch = (int(chext.get("cx")), int(chext.get("cy"))) if chext is not None else (w, h)
    sx = w / cw if cw else 1.0
    sy = h / ch if ch else 1.0
    T = Affine.translate(x, y) * Affine.scale(sx, sy) * Affine.translate(-cx0, -cy0)
    return _flip_rot(T, x, y, w, h, xf)


# ---------------------------------------------------------------- colours
PRESET = {"black": "000000", "white": "FFFFFF", "gray": "808080", "grey": "808080", "red": "FF0000",
          "blue": "0000FF", "green": "008000", "darkGray": "A9A9A9", "lightGray": "D3D3D3"}


def luminance(hexv):
    if not hexv or len(hexv) != 6:
        return None
    r, g, b = (int(hexv[i:i + 2], 16) / 255 for i in (0, 2, 4))
    f = lambda u: u / 12.92 if u <= 0.04045 else ((u + 0.055) / 1.055) ** 2.4  # noqa: E731
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


class Theme:
    def __init__(self, theme_xml, clrmap):
        self.colours, self.fonts, self.line_widths = {}, {}, []
        if theme_xml is not None:
            cs = theme_xml.find(".//a:clrScheme", NS)
            if cs is not None:
                for ch in cs:
                    c = ch[0] if len(ch) else None
                    if c is None:
                        continue
                    v = c.get("val") if local(c) == "srgbClr" else c.get("lastClr")
                    self.colours[local(ch)] = (v or "").upper()
            for tag, key in (("majorFont", "+mj-lt"), ("minorFont", "+mn-lt")):
                lat = theme_xml.find(f".//a:fontScheme/a:{tag}/a:latin", NS)
                if lat is not None:
                    self.fonts[key] = lat.get("typeface")
            self.line_widths = [int(ln.get("w", "9525")) for ln in theme_xml.findall(".//a:fmtScheme/a:lnStyleLst/a:ln", NS)]
        self.line_styles = theme_xml.findall('.//a:fmtScheme/a:lnStyleLst/a:ln', NS) if theme_xml is not None else []
        self.fill_styles = theme_xml.findall('.//a:fmtScheme/a:fillStyleLst/*', NS) if theme_xml is not None else []
        self.clrmap = clrmap or {}

    def paint(self, c):
        from recolour.deck import resolve
        return resolve(c, (self.colours, self.clrmap)) if c is not None else (None, None, True)

    def colour(self, c):
        return self.paint(c)[0]

    def brush(self, fill, placeholder=None):
        """Unknown brushes have visible=None, not a fabricated visible colour."""
        kind = local(fill) if fill is not None else None
        unknown = dict(visible=None, colour=None, kind=kind, verified=False)
        if kind == 'noFill':
            return dict(visible=False, colour=None, verified=True)
        nodes = list(fill) if kind == 'solidFill' else (fill.findall('a:gsLst/a:gs/*', NS) if kind == 'gradFill' else [])
        if not nodes:
            return unknown
        from recolour.deck import MOD_TAGS, ALPHA_TAGS
        paints = []
        for node in nodes:
            if node.tag == A+'schemeClr' and node.get('val') == 'phClr':
                if placeholder is None:
                    return unknown
                ref = copy.deepcopy(placeholder)
                ref.extend(copy.deepcopy(ch) for ch in node)
                node = ref
            hx, alpha, approx = self.paint(node)
            if hx is None:
                return unknown
            paints.append((hx, 1.0 if alpha is None else alpha, approx, all(ch.tag in {A+t for t in MOD_TAGS|ALPHA_TAGS} for ch in node)))
        return dict(visible=any(p[1] > 0 for p in paints) if all(p[3] for p in paints) else None,
                    opacity_verified=all(p[3] for p in paints), colour=paints[0][0] if kind=='solidFill' else None,
                    alpha=paints[0][1] if kind=='solidFill' else None, verified=not any(p[2] for p in paints), kind=kind)

    def font(self, face):
        return self.fonts.get(face, face) if face else face


# ---------------------------------------------------------------- deck
class Deck:
    """A .pptx held in memory; slides in presentation order. save() writes every untouched part byte for byte."""

    def __init__(self, path):
        self.path = Path(path)
        with zipfile.ZipFile(self.path) as z:
            bad = z.testzip()
            if bad:
                raise ValueError(f"corrupt zip member {bad}")
            self.infos = z.infolist()
            self.parts = {i.filename: z.read(i) for i in self.infos}
        self.trees = {}
        self.dirty = set()
        pres = self.xml("ppt/presentation.xml")
        sz = pres.find("p:sldSz", NS)
        self.slide_w, self.slide_h = int(sz.get("cx")), int(sz.get("cy"))
        rels = self.rels("ppt/presentation.xml")
        self.slide_parts = []
        for sid in pres.findall("p:sldIdLst/p:sldId", NS):
            tgt = rels.get(sid.get(R + "id"))
            if tgt:
                self.slide_parts.append(tgt)
        self._themes = {}

    def xml(self, part):
        if part not in self.trees:
            self.trees[part] = etree.fromstring(self.parts[part])
        return self.trees[part]

    def rels(self, part):
        d, name = part.rsplit("/", 1) if "/" in part else ("", part)
        rp = f"{d}/_rels/{name}.rels" if d else f"_rels/{name}.rels"
        if rp not in self.parts:
            return {}
        out = {}
        for r in etree.fromstring(self.parts[rp]):
            tgt = r.get("Target")
            if r.get("TargetMode") == "External":
                continue
            path = (d + "/" + tgt) if not tgt.startswith("/") else tgt[1:]
            parts = []
            for seg in path.split("/"):
                if seg == "..":
                    parts.pop()
                elif seg and seg != ".":
                    parts.append(seg)
            out[r.get("Id")] = "/".join(parts)
        return out

    def _rel_of_type(self, part, kind):
        d, name = part.rsplit("/", 1)
        rp = f"{d}/_rels/{name}.rels"
        if rp not in self.parts:
            return None
        rels = self.rels(part)
        for r in etree.fromstring(self.parts[rp]):
            if r.get("Type", "").endswith("/" + kind):
                return rels.get(r.get("Id"))
        return None

    def master_of(self, slide_part):
        layout = self._rel_of_type(slide_part, "slideLayout")
        return self._rel_of_type(layout, "slideMaster") if layout else None

    def theme_of(self, slide_part):
        master = self.master_of(slide_part)
        if slide_part in self._themes:
            return self._themes[slide_part]
        theme_xml, clrmap, other = None, {}, None
        if master:
            m = self.xml(master)
            cm_ = m.find("p:clrMap", NS)
            clrmap = dict(cm_.attrib) if cm_ is not None else {}
            tp = self._rel_of_type(master, "theme")
            theme_xml = self.xml(tp) if tp else None
            other = m.find("p:txStyles/p:otherStyle", NS)
        th = Theme(theme_xml, clrmap)
        from recolour.deck import Deck as ColourDeck
        from contextlib import closing
        with closing(ColourDeck(self.path)) as colour_deck:
            th.colours, th.clrmap = colour_deck.theme_of(slide_part)
        th.other_style = other
        th.default_style = self.xml('ppt/presentation.xml').find('p:defaultTextStyle', NS)
        self._themes[slide_part] = th
        return th

    def slides(self, only=None):
        for i, part in enumerate(self.slide_parts, 1):
            if only is not None and i not in only:
                continue
            yield i, part, self.xml(part)

    def touch(self, part):
        self.dirty.add(part)

    def set_slide_size(self, cx=None, cy=None):
        pres = self.xml("ppt/presentation.xml")
        sz = pres.find("p:sldSz", NS)
        if cx:
            sz.set("cx", str(int(round(cx))))
            self.slide_w = int(round(cx))
        if cy:
            sz.set("cy", str(int(round(cy))))
            self.slide_h = int(round(cy))
        self.touch("ppt/presentation.xml")

    def save(self, dest):
        dest = Path(dest)
        if dest.exists():
            raise FileExistsError(f"output exists (each version goes to a new file): {dest}")
        if dest.resolve() == self.path.resolve():
            raise ValueError("output must differ from the input")
        from contextlib import closing
        from recolour.deck import Deck as ColourDeck
        with closing(ColourDeck(self.path)) as out:
            for part in self.dirty:
                out.put(part, etree.tostring(self.trees[part], xml_declaration=True, encoding='UTF-8', standalone=True))
            return out.save(dest,touch_modified=False)


def parse_slides(spec):
    if not spec:
        return None
    out = set()
    for part in str(spec).split(","):
        part = part.strip()
        m = re.fullmatch(r"([1-9]\d*)(?:-([1-9]\d*))?", part)
        if not m:
            raise ValueError(f"invalid slide selector: {part!r}")
        first = int(m.group(1))
        last = int(m.group(2) or first)
        if last < first:
            raise ValueError(f"descending slide range: {part!r}")
        out.update(range(first, last + 1))
    return out


# ---------------------------------------------------------------- fonts and text metrics
class Fonts:
    """Installed fonts resolved like GDI (scripts/prep_word_svgs.FontIndex) plus glyph boxes for ink bounds."""
    _shared = None

    def __init__(self, extra_dirs=()):
        from prep_word_svgs import FontIndex, font_files
        from fontTools.ttLib import TTFont
        self._TTFont = TTFont
        self.index = FontIndex(font_files(list(extra_dirs)))
        self.cache = {}
        self.missing_faces = set()

    @classmethod
    def shared(cls, extra_dirs=()):
        if cls._shared is None:
            cls._shared = cls(extra_dirs)
        return cls._shared

    def get(self, face, bold=False, italic=False):
        key = (face or "", bool(bold), bool(italic))
        if key in self.cache:
            return self.cache[key]
        res = self.index.resolve(face, bold, italic) if face else None
        fallback = False
        if res is None:
            self.missing_faces.add(face)
            res = self.index.resolve("Arial", bold, italic)
            fallback = True
        m = None
        if res is not None:
            label = res[0]
            pick = next((f for f in self.index.faces if f["path"].name == label.split("#")[0]), None)
            if pick is not None:
                m = FaceMetrics(self._TTFont, pick["path"], pick["index"], fallback)
        self.cache[key] = m
        return m


class FaceMetrics:
    def __init__(self, TTFont, path, index, fallback):
        from fontTools.ttLib import TTCollection
        f = TTCollection(path).fonts[index] if str(path).lower().endswith(".ttc") else TTFont(path)
        self.path, self.fallback = path, fallback
        self.upm = f["head"].unitsPerEm
        self.cmap = f.getBestCmap() or {}
        self.hmtx = f["hmtx"].metrics
        os2 = f["OS/2"] if "OS/2" in f else None
        asc = os2.usWinAscent if os2 is not None else f["hhea"].ascent
        desc = os2.usWinDescent if os2 is not None else -f["hhea"].descent
        self.baseline_em = LINE_BOX_EM * asc / max(1, asc + desc)
        self.weight = os2.usWeightClass if os2 is not None else 400
        self.glyphset = f.getGlyphSet()
        self._bounds = {}
        self.notdef_adv = self.hmtx.get(".notdef", (self.upm // 2, 0))[0]

    def glyph(self, ch):
        return self.cmap.get(ord(ch))

    def advance(self, ch):
        g = self.glyph(ch)
        return (self.hmtx[g][0] if g in self.hmtx else self.notdef_adv) / self.upm

    def bounds(self, ch):
        """(xMin, yMin, xMax, yMax) in em, or None for blank glyphs."""
        g = self.glyph(ch)
        if g is None:
            return None
        if g not in self._bounds:
            from fontTools.pens.boundsPen import BoundsPen
            pen = BoundsPen(self.glyphset)
            try:
                self.glyphset[g].draw(pen)
                b = pen.bounds
            except Exception:  # noqa: BLE001
                b = None
            self._bounds[g] = tuple(v / self.upm for v in b) if b else None
        return self._bounds[g]

    def has(self, ch):
        return ord(ch) in self.cmap


# ---------------------------------------------------------------- text model
UNICODE_SUP = dict(zip("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ", "0123456789+-=()ni"))
UNICODE_SUB = dict(zip("₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₒₓₕₖₗₘₙₚₛₜ", "0123456789+-=()aeoxhklmnpst"))
RPR_ORDER = ["ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag",
             "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick",
             "hlinkMouseOver", "rtl", "extLst"]
SPPR_ORDER = ["xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill",
              "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"]
BODYPR_ORDER = ["prstTxWarp", "noAutofit", "normAutofit", "spAutoFit", "scene3d", "sp3d", "flatTx", "extLst"]


def insert_ordered(parent, child, order):
    name = local(child)
    idx = order.index(name) if name in order else len(order)
    for k, ch in enumerate(parent):
        o = order.index(local(ch)) if local(ch) in order else len(order)
        if o > idx:
            parent.insert(k, child)
            return child
    parent.append(child)
    return child


class Run:
    __slots__ = ("el", "rpr", "text", "size", "face", "bold", "italic", "baseline", "spc", "kind")

    def __init__(self, **kw):
        for k in self.__slots__:
            setattr(self, k, kw.get(k))


class Para:
    __slots__ = ("el", "runs", "algn", "lvl", "ln_pct", "ln_pts", "bef_pts", "aft_pts", "end_size")

    def __init__(self, **kw):
        for k in self.__slots__:
            setattr(self, k, kw.get(k))


def _lst_defrpr(body, lvl):
    ls = body.find("a:lstStyle", NS) if body is not None else None
    out = []
    if ls is not None:
        for tag in (f"a:lvl{lvl}pPr", "a:defPPr"):
            d = ls.find(f"{tag}/a:defRPr", NS)
            if d is not None:
                out.append(d)
    return out


def _master_defrpr(theme, lvl):
    st = getattr(theme, "other_style", None)
    if st is None:
        return []
    out = []
    for tag in (f"a:lvl{lvl}pPr", "a:defPPr"):
        d = st.find(f"{tag}/a:defRPr", NS)
        if d is not None:
            out.append(d)
    return out


def _spacing(ppr, tag):
    if ppr is None:
        return None, None
    e = ppr.find(f"a:{tag}", NS)
    if e is None:
        return None, None
    pct, pts = e.find("a:spcPct", NS), e.find("a:spcPts", NS)
    return (int(pct.get("val")) / 100000 if pct is not None else None,
            int(pts.get("val")) / 100 if pts is not None else None)


def paragraphs(body, theme, font_scale=1.0):
    """Paragraphs of a txBody with effective run properties (run -> shape list style -> master other style)."""
    out = []
    for p in body.findall("a:p", NS):
        ppr = p.find("a:pPr", NS)
        lvl = int(ppr.get("lvl", "0")) + 1 if ppr is not None else 1
        p_chain = [ppr] if ppr is not None else []
        for st in (body.find('a:lstStyle', NS), getattr(theme,'other_style',None), getattr(theme,'default_style',None)):
            if st is not None:
                for tag in (f'a:lvl{lvl}pPr','a:defPPr'):
                    q = st.find(tag,NS)
                    if q is not None: p_chain.append(q)
        chain = [q.find('a:defRPr',NS) for q in p_chain if q.find('a:defRPr',NS) is not None]
        algn = next((q.get('algn') for q in p_chain if q.get('algn')),None)
        def spacing(tag):
            return next((_spacing(q,tag) for q in p_chain if q.find('a:'+tag,NS) is not None),(None,None))
        ln_pct, ln_pts = spacing('lnSpc')
        bef = spacing('spcBef')[1] or 0.0
        aft = spacing('spcAft')[1] or 0.0

        def eff(rpr, attr, default=None):
            for src in ([rpr] if rpr is not None else []) + chain:
                if src.get(attr) is not None:
                    return src.get(attr)
            return default

        def eff_face(rpr):
            for src in ([rpr] if rpr is not None else []) + chain:
                lat = src.find("a:latin", NS)
                if lat is not None and lat.get("typeface"):
                    return theme.font(lat.get("typeface"))
            owner=body.getparent()
            ref=owner.find('p:style/a:fontRef',NS) if owner is not None else None
            return theme.font('+mj-lt' if ref is not None and ref.get('idx')=='major' else '+mn-lt')

        runs = []
        for ch in p:
            t = local(ch)
            if t in ("r", "fld"):
                rpr = ch.find("a:rPr", NS)
                tx = "".join(ch.xpath("./a:t/text()", namespaces=NS))
                runs.append(Run(el=ch, rpr=rpr, text=tx, kind=t,
                                size=int(eff(rpr, "sz", "1800")) / 100 * font_scale,
                                face=eff_face(rpr), bold=eff(rpr, "b", "0") in ("1", "true"),
                                italic=eff(rpr, "i", "0") in ("1", "true"),
                                baseline=int(eff(rpr, "baseline", "0")), spc=int(eff(rpr, "spc", "0")) / 100))
            elif t == "br":
                runs.append(Run(el=ch, rpr=ch.find("a:rPr", NS), text="\n", kind="br",
                                size=int(eff(ch.find("a:rPr", NS), "sz", "1800")) / 100 * font_scale,
                                face=eff_face(ch.find("a:rPr", NS)), bold=False, italic=False, baseline=0, spc=0))
        end = p.find("a:endParaRPr", NS)
        end_size = int(eff(end, "sz", "1800")) / 100 * font_scale
        out.append(Para(el=p, runs=runs, algn=algn or "l", lvl=lvl, ln_pct=ln_pct, ln_pts=ln_pts,
                        bef_pts=bef, aft_pts=aft, end_size=end_size))
    return out


def body_props(body):
    bp = body.find("a:bodyPr", NS)
    g = (lambda k, d: int(bp.get(k, d))) if bp is not None else (lambda k, d: int(d))
    scale = 1.0
    autofit = "none"
    if bp is not None:
        na = bp.find("a:normAutofit", NS)
        if na is not None:
            autofit = "norm"
            scale = int(na.get("fontScale", "100000")) / 100000
        elif bp.find("a:spAutoFit", NS) is not None:
            autofit = "shape"
    return dict(l=g("lIns", "91440"), t=g("tIns", "45720"), r=g("rIns", "91440"), b=g("bIns", "45720"),
                wrap=(bp.get("wrap") if bp is not None and bp.get("wrap") else "square"),
                anchor=(bp.get("anchor") if bp is not None and bp.get("anchor") else "t"),
                vert=(bp.get("vert") if bp is not None and bp.get("vert") else "horz"),
                rot=(int(bp.get("rot", "0")) / 60000 if bp is not None else 0.0),
                autofit=autofit, font_scale=scale)


def _run_pieces(fonts, runs):
    """[(char, FaceMetrics, size_pt, baseline, spc_pt)] for the characters of runs (br as '\n')."""
    out = []
    for r in runs:
        fm = fonts.get(r.face, r.bold, r.italic)
        for ch in r.text:
            out.append((ch, fm, r.size, r.baseline, r.spc or 0.0))
    return out


def _piece_adv(piece):
    ch, fm, size, base, spc = piece
    s = size * (SCRIPT_SCALE if base else 1.0)
    return (fm.advance(ch) * s if fm else 0.6 * s) + spc


def wrap_lines(fonts, para, avail_pt, wrap):
    """Lines of a paragraph as lists of pieces, breaking at spaces like PowerPoint (greedy) when wrap == 'square'."""
    pieces = _run_pieces(fonts, para.runs)
    hard = [[]]
    for pc in pieces:
        if pc[0] == "\n":
            hard.append([])
        else:
            hard[-1].append(pc)
    lines = []
    for seg in hard:
        if wrap != "square" or avail_pt is None or avail_pt <= 0:
            lines.append(seg)
            continue
        cur, width, last_space = [], 0.0, -1
        for pc in seg:
            cur.append(pc)
            width += _piece_adv(pc)
            if pc[0] == " ":
                last_space = len(cur) - 1
            trimmed = width - sum(_piece_adv(q) for q in reversed(cur) if q[0] == " ") if cur and cur[-1][0] == " " else width
            if trimmed > avail_pt + 1e-6 and last_space >= 0 and pc[0] != " ":
                head, tail = cur[:last_space + 1], cur[last_space + 1:]
                lines.append(head)
                cur, width = tail, sum(_piece_adv(q) for q in tail)
                last_space = -1
        lines.append(cur)
    return lines


def line_metrics(line):
    """(advance width pt without trailing spaces, ink x0, ink x1 relative to line start, ink above / below baseline pt,
    largest size pt)."""
    pcs = list(line)
    while pcs and pcs[-1][0] == " ":
        pcs.pop()
    x, ink0, ink1, top, bot, big = 0.0, None, None, 0.0, 0.0, 0.0
    for pc in pcs:
        ch, fm, size, base, spc = pc
        s = size * (SCRIPT_SCALE if base else 1.0)
        big = max(big, size)
        b = fm.bounds(ch) if fm else None
        if not ch.isspace() and (not b or getattr(fm, 'fallback', False)):
            raise ValueError(f'unverified ink bounds or fallback face: U+{ord(ch):04X}')
        if b:
            raise_pt = base / 100000 * size
            gx0, gx1 = x + b[0] * s, x + b[2] * s
            ink0 = gx0 if ink0 is None else min(ink0, gx0)
            ink1 = gx1 if ink1 is None else max(ink1, gx1)
            top = max(top, b[3] * s + raise_pt)
            bot = max(bot, -(b[1] * s + raise_pt))
        x += _piece_adv(pc)
    if not big:
        big = max((pc[2] for pc in line), default=0.0)
    return x, ink0, ink1, top, bot, big


class TextLayout:
    """PowerPoint-like layout of one text shape. Coordinates in the shape's local frame (EMU from its top-left,
    before rotation); slide coordinates through item.T_local."""

    def __init__(self, item, fonts, theme):
        self.item = item
        body = item.el.find("p:txBody", NS)
        self.body = body
        self.bp = body_props(body)
        self.paras = paragraphs(body, theme, self.bp["font_scale"])
        T = item.T_local
        sx, sy = math.hypot(T.a,T.d), math.hypot(T.b,T.e)
        if min(sx,sy) < 1e-12 or abs(T.a*T.b + T.d*T.e) > 1e-8*sx*sy:
            raise ValueError('unverified sheared or singular text transform')
        self.display_T = T * Affine.scale(1/sx, 1/sy)
        w, h = self.display_ext = item.ext[0]*sx, item.ext[1]*sy
        vert = self.bp["vert"]
        self.vertical = vert in ("vert", "vert270", "eaVert", "wordArtVert", "mongolianVert", "wordArtVertRtl")
        self.box_w, self.box_h = (h, w) if self.vertical else (w, h)
        self.avail = self.box_w - self.bp["l"] - self.bp["r"]
        self.lines = []      # dict per line
        self.compute(fonts)

    def compute(self, fonts):
        bp = self.bp
        avail_pt = pt(self.avail)
        y = 0.0
        lines = []
        for pi, para in enumerate(self.paras):
            y += para.bef_pts * EMU_PT if pi else 0.0
            plines = wrap_lines(fonts, para, avail_pt, bp["wrap"]) if para.runs else [[]]
            for ln in plines:
                adv, ink0, ink1, top, bot, big = line_metrics(ln)
                if not ln:
                    big = para.end_size
                fm0 = next((pc[1] for pc in ln if pc[1] is not None), None)
                base_em = fm0.baseline_em if fm0 else 0.98
                lh = (para.ln_pts if para.ln_pts else LINE_BOX_EM * big * (para.ln_pct or 1.0))
                base = y + (base_em * big) * EMU_PT + (lh - LINE_BOX_EM * big) * EMU_PT * 0  # baseline from top
                lines.append(dict(para=pi, pieces=ln, adv=adv * EMU_PT, ink0=None if ink0 is None else ink0 * EMU_PT,
                                  ink1=None if ink1 is None else ink1 * EMU_PT, top=top * EMU_PT, bot=bot * EMU_PT,
                                  size=big, y=y, h=lh * EMU_PT, base=base, algn=para.algn,
                                  text="".join(pc[0] for pc in ln)))
                y += lh * EMU_PT
            y += para.aft_pts * EMU_PT
        total = y
        inner_h = self.box_h - bp["t"] - bp["b"]
        if bp["anchor"] == "ctr":
            y0 = bp["t"] + (inner_h - total) / 2
        elif bp["anchor"] == "b":
            y0 = bp["t"] + inner_h - total
        else:
            y0 = bp["t"]
        for ln in lines:
            if ln["algn"] == "ctr":
                x = bp["l"] + (self.avail - ln["adv"]) / 2
            elif ln["algn"] == "r":
                x = bp["l"] + self.avail - ln["adv"]
            else:
                x = bp["l"]
            ln["x"] = x
            ln["y"] += y0
            ln["base"] += y0
        self.lines = lines
        self.total_h = total

    def text_frame_to_local(self):
        """Transform from text-frame coordinates (box_w x box_h, unrotated text) to the shape's local frame."""
        w, h = self.display_ext
        vert = self.bp["vert"]
        T = Affine()
        if self.vertical:
            ang = -90 if vert == "vert270" else 90
            # text frame is (h x w) centred on the shape centre, rotated by ang
            T = Affine.rotate_about(ang, w / 2, h / 2) * Affine.translate((w - h) / 2, (h - w) / 2)
        if self.bp["rot"]:
            T = Affine.rotate_about(self.bp["rot"], w / 2, h / 2) * T
        return T

    def ink_boxes_local(self):
        """Ink rectangles per line in text-frame coordinates: (x0, y0, x1, y1)."""
        out = []
        for ln in self.lines:
            if ln["ink0"] is None:
                continue
            out.append((ln["x"] + ln["ink0"], ln["base"] - ln["top"], ln["x"] + ln["ink1"], ln["base"] + ln["bot"]))
        return out

    def ink_polys(self):
        """Ink rectangles per line as 4-corner polygons in slide coordinates."""
        T = self.display_T * self.text_frame_to_local()
        return [[T(x, y) for x, y in ((x0, y0), (x1, y0), (x1, y1), (x0, y1))] for x0, y0, x1, y1 in self.ink_boxes_local()]

    def ink_bbox(self):
        pts = [p for poly in self.ink_polys() for p in poly]
        if not pts:
            return None
        xs, ys = [p[0] for p in pts], [p[1] for p in pts]
        return (min(xs), min(ys), max(xs), max(ys))

    def max_line_adv(self):
        return max((ln["adv"] for ln in self.lines), default=0.0)

    def break_signature(self):
        return [ln["text"].rstrip() for ln in self.lines]


# ---------------------------------------------------------------- shape items
class Item:
    """A leaf shape (sp, cxnSp, pic) or graphicFrame with its transforms in slide space."""

    def __init__(self, el, T_parent, top, depth, theme):
        self.el, self.tag, self.T_parent, self.top, self.depth, self.theme = el, local(el), T_parent, top, depth, theme
        nv = el.find(".//p:cNvPr", NS)
        self.id = nv.get("id") if nv is not None else None
        self.name = nv.get("name", "") if nv is not None else ""
        xf = xfrm_of(el)
        self.xf = xf
        if xf is not None and xf.find("a:off", NS) is not None:
            off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
            self.off = (int(off.get("x")), int(off.get("y")))
            self.ext = (int(ext.get("cx")), int(ext.get("cy")))
            self.rot = int(xf.get("rot", "0")) / 60000.0
            self.flipH = xf.get("flipH") in ("1", "true")
            self.flipV = xf.get("flipV") in ("1", "true")
            x, y = self.off
            w, h = self.ext
            self.T_local = T_parent * _flip_rot(Affine.translate(x, y), x, y, w, h, xf)
        else:
            self.off = self.ext = None
            self.rot, self.flipH, self.flipV = 0.0, False, False
            self.T_local = None
        self.role = None
        self.panel = None
        self.info = {}
        self._layout = None
        self._paths = None

    # --- geometry
    @property
    def corners(self):
        if self.T_local is None:
            return None
        w, h = self.ext
        return [self.T_local(x, y) for x, y in ((0, 0), (w, 0), (w, h), (0, h))]

    @property
    def bbox(self):
        c = self.corners
        if c is None:
            return None
        xs, ys = [p[0] for p in c], [p[1] for p in c]
        return (min(xs), min(ys), max(xs), max(ys))

    @property
    def centre(self):
        b = self.bbox
        return ((b[0] + b[2]) / 2, (b[1] + b[3]) / 2) if b else None

    @property
    def sppr(self):
        return self.el.find("p:spPr", NS)

    def geom_kind(self):
        sp = self.sppr
        if sp is None:
            return None
        if sp.find("a:custGeom", NS) is not None:
            return "cust"
        pg = sp.find("a:prstGeom", NS)
        return ("prst:" + pg.get("prst")) if pg is not None else None

    def paths(self):
        """[(points [(x, y) slide], closed, has_curves, path element)] - curves flattened."""
        if self._paths is not None:
            return self._paths
        out = []
        if self.T_local is None:
            self._paths = out
            return out
        w, h = self.ext
        kind = self.geom_kind()
        if kind == "cust":
            for path in self.sppr.findall("a:custGeom/a:pathLst/a:path", NS):
                pw, ph = int(path.get("w", "0") or 0), int(path.get("h", "0") or 0)
                kx = w / pw if pw else 0.0
                ky = h / ph if ph else 0.0
                sub, closed, curves = [], False, False

                def num(v, full):
                    try:
                        return int(v)
                    except (TypeError, ValueError):
                        raise ValueError(f'{self.label()}: unresolved custom geometry guide {v!r}')

                def P_(q):
                    return self.T_local(num(q.get("x"), pw) * kx, num(q.get("y"), ph) * ky)

                cur = None
                for cmd in path:
                    t = local(cmd)
                    if t == "moveTo":
                        if sub:
                            out.append((sub, closed, curves, path))
                        sub, closed = [P_(cmd.find("a:pt", NS))], False
                        cur = sub[-1]
                    elif t == "lnTo":
                        sub.append(P_(cmd.find("a:pt", NS)))
                    elif t in ("cubicBezTo", "quadBezTo"):
                        pts = [P_(q) for q in cmd.findall("a:pt", NS)]
                        p0 = sub[-1] if sub else pts[0]
                        curves = True
                        for k in range(1, 9):
                            s = k / 8
                            if t == "cubicBezTo":
                                c1, c2, p3 = pts
                                x = (1 - s) ** 3 * p0[0] + 3 * (1 - s) ** 2 * s * c1[0] + 3 * (1 - s) * s * s * c2[0] + s ** 3 * p3[0]
                                y = (1 - s) ** 3 * p0[1] + 3 * (1 - s) ** 2 * s * c1[1] + 3 * (1 - s) * s * s * c2[1] + s ** 3 * p3[1]
                            else:
                                c1, p3 = pts
                                x = (1 - s) ** 2 * p0[0] + 2 * (1 - s) * s * c1[0] + s * s * p3[0]
                                y = (1 - s) ** 2 * p0[1] + 2 * (1 - s) * s * c1[1] + s * s * p3[1]
                            sub.append((x, y))
                    elif t == "arcTo":
                        raise ValueError(f'{self.label()}: arcTo curve bounds unverified; use rendering')
                    elif t == "close":
                        closed = True
                    cur = sub[-1] if sub else cur
                if sub:
                    out.append((sub, closed, curves, path))
        elif kind in ("prst:line", "prst:straightConnector1"):
            out.append(([self.T_local(0, 0), self.T_local(w, h)], False, False, None))
        elif kind in ("prst:ellipse",):
            pts = [self.T_local(w / 2 + w / 2 * math.cos(2 * math.pi * k / 24), h / 2 + h / 2 * math.sin(2 * math.pi * k / 24))
                   for k in range(24)]
            out.append((pts, True, True, None))
        elif kind is not None or self.tag == "pic":
            out.append((self.corners, True, False, None))
        self._paths = out
        return out

    def segments(self):
        segs = []
        for pts, closed, curves, _ in self.paths():
            for a, b in zip(pts, pts[1:]):
                segs.append((a, b))
            if closed and len(pts) > 2:
                segs.append((pts[-1], pts[0]))
        return segs

    def straight_only(self):
        ps = self.paths()
        return bool(ps) and not any(c for _, _, c, _ in ps)

    def any_closed(self):
        return any(cl for _, cl, _, _ in self.paths())

    # --- line and fill
    def line(self):
        """dict(visible, colour, w EMU, el) of the outline (a:ln, then p:style lnRef)."""
        sp = self.sppr
        if sp is None:
            return dict(visible=False, colour=None, w=0, el=None)
        ln = sp.find("a:ln", NS)
        style = self.el.find("p:style/a:lnRef", NS)
        brush_tags = {'noFill','solidFill','gradFill','pattFill'}
        paint = next((c for c in ln if local(c) in brush_tags), None) if ln is not None else None
        w = ln.get('w') if ln is not None else None
        idx = int(style.get('idx','0')) if style is not None else 0
        if idx and idx <= len(self.theme.line_styles):
            base = self.theme.line_styles[idx-1]
            if paint is None:
                paint = next((c for c in base if local(c) in brush_tags), None)
            if w is None:
                w = base.get('w')
        result = self.theme.brush(paint, style[0] if style is not None and len(style) else None)
        if paint is None and ln is None and idx==0 and self.el.find('.//p:ph', NS) is None:
            result = dict(visible=False, colour=None, verified=True)
        return dict(result, w=int(w) if w is not None else (0 if result['visible'] is False else None), el=ln)

    def fill(self):
        sp = self.sppr
        if sp is None:
            return dict(visible=False, colour=None)
        for tag in ('noFill','solidFill','gradFill','blipFill','pattFill','grpFill'):
            fill = sp.find('a:'+tag,NS)
            if fill is not None:
                return self.theme.brush(fill)
        style = self.el.find('p:style/a:fillRef',NS)
        idx = int(style.get('idx','0')) if style is not None else 0
        if idx:
            fill = self.theme.fill_styles[idx-1] if idx <= len(self.theme.fill_styles) else None
            return self.theme.brush(fill, style[0] if len(style) else None)
        if self.tag == 'pic' or self.el.find('.//p:ph', NS) is not None:
            return dict(visible=None, colour=None, verified=False, kind='picture or inherited')
        return dict(visible=False, colour=None, verified=True)

    # --- text
    def has_text(self):
        return bool(self.text().strip())

    def text(self):
        b = self.el.find("p:txBody", NS)
        if b is None:
            return '\n'.join(self.el.xpath('.//a:tbl//a:t/text()', namespaces=NS))
        parts = []
        for p in b.findall("a:p", NS):
            parts.append("".join(p.xpath(".//a:t/text()", namespaces=NS)))
        return "\n".join(parts)

    def layout(self, fonts):
        if self.has_text() and (self.tag == 'graphicFrame' or self.T_local is None or self.el.find('.//p:ph',NS) is not None):
            raise ValueError(f'unverified table or placeholder text layout: #{self.id}')
        if self._layout is None and self.el.find("p:txBody", NS) is not None and self.T_local is not None:
            self._layout = TextLayout(self, fonts, self.theme)
        return self._layout

    def invalidate(self):
        self._layout = None
        self._paths = None
        xf = xfrm_of(self.el)
        if xf is not None and xf.find("a:off", NS) is not None:
            off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
            self.off = (int(off.get("x")), int(off.get("y")))
            self.ext = (int(ext.get("cx")), int(ext.get("cy")))
            self.rot = int(xf.get("rot", "0")) / 60000.0
            x, y = self.off
            w, h = self.ext
            self.T_local = self.T_parent * _flip_rot(Affine.translate(x, y), x, y, w, h, xf)

    def ink_bbox(self, fonts):
        lay = self.layout(fonts)
        return lay.ink_bbox() if lay else None

    def text_angle(self):
        """Reading direction of the text in degrees (0 horizontal, 90 / 270 vertical), from shape + bodyPr."""
        lay_vert = 0
        b = self.el.find("p:txBody/a:bodyPr", NS)
        if b is not None:
            v = b.get("vert")
            lay_vert = 270 if v == "vert270" else 90 if v in ("vert", "eaVert") else 0
            lay_vert += int(b.get("rot", "0")) / 60000
        T = self.T_local
        if T is None:
            return 0.0
        ang = math.degrees(math.atan2(T.d, T.a))
        return (ang + lay_vert) % 360

    def label(self):
        return f"#{self.id} {self.name!r}" + (f" {self.text()[:30]!r}" if self.has_text() else "")


def walk(tree, theme):
    """All leaf items (sp, cxnSp, pic, graphicFrame) of a slide in z-order with their transforms."""
    out = []
    root = tree.find("p:cSld/p:spTree", NS)

    def rec(node, T, top, depth):
        for ch in node:
            t = local(ch)
            if t == "grpSp":
                rec(ch, T * group_child_transform(ch), top if top is not None else ch, depth + 1)
            elif t in LEAF or t == "graphicFrame":
                out.append(Item(ch, T, top if top is not None else ch, depth, theme))
            elif t == "AlternateContent":
                choice = ch.find("{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice")
                if choice is not None:
                    rec(choice, T, top, depth)
    rec(root, Affine(), None, 0)
    return out


# ---------------------------------------------------------------- edit primitives
def move(item, dx, dy):
    """Translate an item by (dx, dy) slide EMU."""
    if abs(dx) < 0.5 and abs(dy) < 0.5:
        return
    L = item.T_parent
    inv = Affine(L.a, L.b, 0, L.d, L.e, 0).inv()
    ux, uy = inv.vec(dx, dy)
    off = item.xf.find("a:off", NS)
    off.set("x", str(int(round(int(off.get("x")) + ux))))
    off.set("y", str(int(round(int(off.get("y")) + uy))))
    item.invalidate()


def set_box(item, x0, y0, x1, y1):
    """Give an unrotated item the slide box (x0, y0, x1, y1). Returns False if the item or its groups rotate."""
    if item.rot % 360 or not item.T_parent.axis_aligned():
        return False
    inv = item.T_parent.inv()
    (ax, ay), (bx, by) = inv(x0, y0), inv(x1, y1)
    off, ext = item.xf.find("a:off", NS), item.xf.find("a:ext", NS)
    off.set("x", str(int(round(min(ax, bx)))))
    off.set("y", str(int(round(min(ay, by)))))
    ext.set("cx", str(max(0, int(round(abs(bx - ax))))))
    ext.set("cy", str(max(0, int(round(abs(by - ay))))))
    item.invalidate()
    return True


def set_ext_keep(item, new_w=None, new_h=None, anchor=(0.0, 0.0)):
    """Change ext (local units) keeping the local point (anchor[0] * w, anchor[1] * h) fixed on the slide."""
    w, h = item.ext
    before = item.T_local(anchor[0] * w, anchor[1] * h)
    ext = item.xf.find("a:ext", NS)
    if new_w is not None:
        ext.set("cx", str(max(0, int(round(new_w)))))
    if new_h is not None:
        ext.set("cy", str(max(0, int(round(new_h)))))
    item.invalidate()
    w2, h2 = item.ext
    after = item.T_local(anchor[0] * w2, anchor[1] * h2)
    move(item, before[0] - after[0], before[1] - after[1])


def set_line_width(item, w_emu):
    sp = item.sppr
    ln = sp.find("a:ln", NS)
    if ln is None:
        ln = insert_ordered(sp, etree.Element(A + "ln"), SPPR_ORDER)
    old = ln.get("w")
    ln.set("w", str(int(round(w_emu))))
    return old


def set_solid_line(item, w_emu, colour):
    sp = item.sppr
    ln = sp.find("a:ln", NS)
    if ln is None:
        ln = insert_ordered(sp, etree.Element(A + "ln"), SPPR_ORDER)
    for ch in list(ln):
        if local(ch) in ("noFill", "solidFill", "gradFill", "pattFill"):
            ln.remove(ch)
    sf = etree.Element(A + "solidFill")
    etree.SubElement(sf, A + "srgbClr", val=colour)
    ln.insert(0, sf)
    ln.set("w", str(int(round(w_emu))))


def path_to_slide(item, path):
    """Affine from a custGeom path's own units to slide space."""
    pw, ph = int(path.get("w", "0") or 0), int(path.get("h", "0") or 0)
    w, h = item.ext
    return item.T_local * Affine.scale(w / pw if pw else 0.0, h / ph if ph else 0.0)


def ensure_rpr(run_el):
    rpr = run_el.find("a:rPr", NS)
    if rpr is None:
        rpr = etree.Element(A + "rPr", lang="en-US")
        run_el.insert(0, rpr)
    return rpr


def set_faces(rpr, face):
    """latin, ea, cs and sym all to face (created when missing, schema order kept)."""
    for slot in ("latin", "ea", "cs", "sym"):
        e = rpr.find(f"a:{slot}", NS)
        if e is None:
            e = insert_ordered(rpr, etree.Element(A + slot), RPR_ORDER)
        e.set("typeface", face)
        for k in ("panose", "pitchFamily", "charset"):
            e.attrib.pop(k, None)


def set_autofit(body, kind="noAutofit"):
    bp = body.find("a:bodyPr", NS)
    if bp is None:
        bp = etree.Element(A + "bodyPr")
        body.insert(0, bp)
    for t in ("noAutofit", "normAutofit", "spAutoFit"):
        for e in bp.findall(f"a:{t}", NS):
            bp.remove(e)
    insert_ordered(bp, etree.Element(A + kind), BODYPR_ORDER)
    return bp


# ---------------------------------------------------------------- overrides and reports
def load_overrides(path):
    """JSON: {"slides": {"3": {"12": "tick_label", "15": {"role": "axis_title", "panel": "40"},
    "frames": ["40"], "size_class": {"40": "wide"}}}}. Shape keys are cNvPr ids of that slide."""
    if not path:
        return {}
    data = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    return data.get("slides", data)


class Report:
    def __init__(self, step, src, profile_name, mode):
        self.data = dict(step=step, source=str(src), source_sha256=sha256(src), profile=profile_name, mode=mode,
                         changes=[], decisions=[], review=[], counts={})

    def change(self, slide, item, what, **kw):
        self.data["changes"].append(dict(slide=slide, shape=item.id if item is not None else None,
                                         name=item.name if item is not None else None, what=what, **kw))

    def decide(self, text, **kw):
        self.data["decisions"].append(dict(text=text, **kw))

    def review(self, slide, item, why, **kw):
        self.data["review"].append(dict(slide=slide, shape=item.id if item is not None else None,
                                        label=item.label() if item is not None else None, why=why, **kw))

    def count(self, key, n=1):
        self.data["counts"][key] = self.data["counts"].get(key, 0) + n

    def write(self, path, out_deck=None):
        if out_deck is not None and Path(out_deck).exists():
            self.data["output"] = str(out_deck)
            self.data["output_sha256"] = sha256(out_deck)
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        Path(path).write_text(json.dumps(self.data, ensure_ascii=False, indent=1, default=_json_default),
                              encoding="utf-8")

    def summary(self):
        d = self.data
        return (f"[{d['step']}] changes {len(d['changes'])}, review {len(d['review'])}, decisions {len(d['decisions'])}; "
                + ", ".join(f"{k} {v}" for k, v in sorted(d["counts"].items())))


def _json_default(o):
    if isinstance(o, (set, tuple)):
        return list(o)
    if isinstance(o, Path):
        return str(o)
    return repr(o)


def common_args(ap, out=True):
    ap.add_argument("deck", help="input .pptx (never modified)")
    if out:
        ap.add_argument("out", help="output .pptx (must not exist; ignored with --mode exact)")
    ap.add_argument("--profile", default="default", help="profile name in profiles/ or a .json path")
    ap.add_argument("--overrides", help="JSON role overrides (see layout_core.load_overrides)")
    ap.add_argument("--slides", help="slide numbers, e.g. 1,3-5 (default all)")
    ap.add_argument("--report", help="report .json (default: next to the output / input)")
    ap.add_argument("--font-dir", action="append", default=[], help="extra font folder for metrics")
    ap.add_argument("--mode", choices=("unify", "exact"), default="unify",
                    help="unify (default): apply the profile; exact: change nothing, only report")
    return ap


def default_report_path(args, step):
    if args.report:
        return Path(args.report)
    base = Path(args.out) if getattr(args, "out", None) else Path(args.deck)
    return base.with_name(base.stem + f".{step}.json")


def deepcopy(el):
    return copy.deepcopy(el)


def text_pt_table(profile, table="text_pt"):
    fig = profile["figure"]
    return fig.get(table) or fig["text_pt"]


def fmt_cm(v):
    return f"{v / EMU_CM:.3f}"


def is_numeric_label(s):
    s = s.strip().replace("−", "-").replace(" ", "").replace(",", "")
    return bool(re.fullmatch(r"[-+]?(\d+(\.\d*)?|\.\d+)([eE][-+]?\d+)?\s*(%|°|°C|K)?", s)
                or re.fullmatch(r"[-+]?\d+(\.\d+)?\s*[×x]\s*10\s*[-+−]?\d*", s)
                or re.fullmatch(r"10\s*[-+−]?\d+", s))
