"""Shared PPTX helpers for the recolour scripts.

Deck            open a .pptx, parse parts lazily, replace / add parts, write a NEW file (never the source; existing
                outputs are refused), touch dcterms:modified only
slides()        slide parts in presentation order (1-based numbers as PowerPoint shows them)
theme_of()      theme colours + colour map (master clrMap, layout / slide overrides) for a slide
resolve()       effective sRGB hex and alpha of any DrawingML colour element (srgbClr, schemeClr, prstClr, sysClr,
                scrgbClr, hslClr) with its transforms (lumMod/lumOff/satMod/hue*/tint/shade/alpha*/inv/comp/gray)
colour_uses()   every colour element of a slide or chart part with its role (fill, line, text, grad, effect, ...),
                its owner shape (id, name, group chain) and the owner's box in slide EMU
exceptions      colour.alpha_exceptions entries of the form {"slide": 2, "shape": "regex", "id": 17,
                "keep": ["alpha", "effects", "gradient", "faces", "picture_alpha"]}; free-text entries are reported
                as not machine-applicable
selectors       "SLIDE[:NAME-REGEX]" strings ("3", "3:^Colour bar", "*:Legend") for command-line options
"""
import copy
import datetime as _dt
import math
import posixpath
import re
import zipfile
from pathlib import Path

from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dcterms": "http://purl.org/dc/terms/",
}
A = "{%s}" % NS["a"]
P = "{%s}" % NS["p"]
R = "{%s}" % NS["r"]
C = "{%s}" % NS["c"]

REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
REL_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

COLOUR_TAGS = ("srgbClr", "schemeClr", "prstClr", "sysClr", "scrgbClr", "hslClr")
COLOUR_QN = {A + t for t in COLOUR_TAGS}
OWNER_QN = {P + "sp", P + "cxnSp", P + "pic", P + "graphicFrame", P + "grpSp"}
LINE_ROLES = {"line", "lgrad", "text", "text-line", "text-grad", "style-line", "style-font", "bullet", "table-line"}
FILL_ROLES = {"fill", "grad", "patt", "style-fill", "background", "group-fill", "table-fill", "text-highlight"}
PARSER = etree.XMLParser(huge_tree=True, remove_blank_text=False)
EMU_CM = 360000.0


def ln(el):
    return etree.QName(el).localname


def qa(tag):
    return A + tag


def xml_bytes(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ---------------------------------------------------------------- package
class Deck:
    def __init__(self, path):
        self.path = Path(path)
        self.zf = zipfile.ZipFile(self.path)
        self.infos = {i.filename: i for i in self.zf.infolist()}
        self.order = [i.filename for i in self.zf.infolist()]
        if len(self.order)!=len(self.infos):
            self.zf.close()
            raise ValueError('ambiguous duplicate package part')
        self._xml = {}
        self._dirty = set()
        self._bytes = {}          # replaced or new binary parts
        self._theme_cache = {}

    def close(self):
        self.zf.close()

    # parts
    def has(self, name):
        return name in self.infos or name in self._bytes or name in self._xml

    def read(self, name):
        if name in self._xml and name in self._dirty:
            return xml_bytes(self._xml[name])
        if name in self._bytes:
            return self._bytes[name]
        return self.zf.read(name)

    def read_original(self, name):
        return self.zf.read(name)

    def xml(self, name):
        if name not in self._xml:
            self._xml[name] = etree.fromstring(self.read(name), PARSER)
        return self._xml[name]

    def touch(self, name):
        self._dirty.add(name)

    def put(self, name, data):
        self._xml.pop(name, None)
        self._dirty.discard(name)
        self._bytes[name] = data

    def changed_parts(self):
        return sorted(self._dirty | set(self._bytes))

    # relationships
    @staticmethod
    def rels_name(part):
        d, b = posixpath.split(part)
        return posixpath.join(d, "_rels", b + ".rels")

    def rels(self, part):
        rn = self.rels_name(part)
        if not self.has(rn):
            return []
        out = []
        base = posixpath.dirname(part)
        for e in self.xml(rn):
            t, mode = e.get("Target"), e.get("TargetMode")
            if mode == "External":
                abs_ = None
            elif t.startswith("/"):
                abs_ = t.lstrip("/")
            else:
                abs_ = posixpath.normpath(posixpath.join(base, t))
            out.append({"Id": e.get("Id"), "Type": e.get("Type"), "Target": t, "abs": abs_, "el": e})
        return out

    def rel_target(self, part, rid):
        for r in self.rels(part):
            if r["Id"] == rid:
                return r["abs"]
        return None

    def add_rel(self, part, rtype, target_abs):
        """New relationship from part to target_abs (relative Target); returns its Id."""
        rn = self.rels_name(part)
        root = self.xml(rn)
        ids = [int(m.group(1)) for e in root if (m := re.fullmatch(r"rId(\d+)", e.get("Id", "")))]
        rid = f"rId{max(ids, default=0) + 1}"
        rel = posixpath.relpath(target_abs, posixpath.dirname(part))
        etree.SubElement(root, "{%s}Relationship" % NS["pr"], Id=rid, Type=rtype, Target=rel)
        self.touch(rn)
        return rid

    def ensure_default_content_type(self, ext, ctype):
        root = self.xml("[Content_Types].xml")
        for d in root.findall("ct:Default", NS):
            if d.get("Extension", "").lower() == ext.lower():
                return False
        el = etree.Element("{%s}Default" % NS["ct"], Extension=ext, ContentType=ctype)
        first_override = root.find("ct:Override", NS)
        (first_override.addprevious(el) if first_override is not None else root.append(el))
        self.touch("[Content_Types].xml")
        return True

    # structure
    def slides(self):
        pres = "ppt/presentation.xml"
        root = self.xml(pres)
        rid_to = {r["Id"]: r["abs"] for r in self.rels(pres)}
        lst = root.find("p:sldIdLst", NS)
        if lst is None:
            return []
        return [(i, rid_to[s.get(R + "id")]) for i, s in enumerate(lst, 1)]

    def charts_of(self, slide_part):
        return [r["abs"] for r in self.rels(slide_part) if r["Type"] == REL_CHART and r["abs"]]

    def theme_of(self, slide_part):
        """(theme colour dict name -> hex, colour map dict) for a slide (or layout / master)."""
        if slide_part in self._theme_cache:
            return self._theme_cache[slide_part]
        chain = [slide_part]
        cur = slide_part
        for rtype in (REL_LAYOUT, REL_MASTER):
            nxt = next((r["abs"] for r in self.rels(cur) if r["Type"] == rtype), None)
            if nxt is None:
                break
            chain.append(nxt)
            cur = nxt
        master = chain[-1] if len(chain)==3 else None
        theme_part = next((r["abs"] for r in self.rels(master) if r["Type"] == REL_THEME), None) if master else None
        colours = {}
        if theme_part and self.has(theme_part):
            cs = self.xml(theme_part).find(".//a:themeElements/a:clrScheme", NS)
            if cs is not None:
                for ch in cs:
                    c = next(iter(ch), None)
                    if c is None:
                        continue
                    hx, alpha, approx = resolve(c, ({}, {}))
                    if hx and alpha is None and not approx:
                        colours[ln(ch)] = hx
        cmap = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
        if master:
            cm = self.xml(master).find("p:clrMap", NS)
            if cm is not None:
                cmap.update(cm.attrib)
        master_map = dict(cmap)
        for part in reversed(chain[:-1] if master else chain):   # layout, then slide
            if self.xml(part).find('p:clrMapOvr/a:masterClrMapping', NS) is not None:
                cmap = dict(master_map)
            ov = self.xml(part).find("p:clrMapOvr/a:overrideClrMapping", NS)
            if ov is not None:
                cmap.update(ov.attrib)
        # A themeOverride may replace entire colour schemes. Never use stale master values.
        if any(r['Type'].endswith('/themeOverride') for p in chain for r in self.rels(p)):
            colours = {}
        self._theme_cache[slide_part] = (colours, cmap)
        return colours, cmap

    def part_theme(self, host, part):
        colours, cmap = self.theme_of(host)
        if part == host:
            return colours, cmap
        if any(r['Type'].endswith(('/themeOverride','/theme')) for r in self.rels(part)):
            return {}, {}  # chart-local theme replacement remains unverified
        override = self.xml(part).find('c:clrMapOvr', NS)
        if override is not None:
            if len(override):
                return {}, {}  # unknown alternate representation
            cmap = {**cmap, **override.attrib}
        return colours, cmap

    # writing
    def save(self, out, touch_modified=True):
        out = Path(out)
        if out.resolve() == self.path.resolve():
            raise SystemExit("refusing to overwrite the source deck")
        if out.exists():
            raise SystemExit(f"output exists (every version goes to a new file): {out}")
        if touch_modified and "docProps/core.xml" in self.infos:
            core = self.xml("docProps/core.xml")
            m = core.find("dcterms:modified", NS)
            if m is not None:
                m.text = _dt.datetime.now(_dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
                self.touch("docProps/core.xml")
        out.parent.mkdir(parents=True, exist_ok=True)
        # Unique staging path; publish with a no-replace operation (also under concurrent writers).
        import tempfile
        import os
        with tempfile.TemporaryDirectory(dir=out.parent) as stage:
            tmp = Path(stage) / 'output.pptx'
            self._write_checked(tmp)
            if os.name == 'nt':
                tmp.rename(out)  # Windows rename fails if target exists
            else:
                os.link(tmp, out)
        return out

    def _write_checked(self, tmp):
        written = set()
        with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as z:
            for name in self.order:
                info = self.infos[name]
                if name in self._dirty:
                    data = xml_bytes(self._xml[name])
                elif name in self._bytes:
                    data = self._bytes[name]
                else:
                    data = self.zf.read(name)
                zi = copy.copy(info)
                z.writestr(zi, data)
                written.add(name)
            for name in sorted((self._dirty | set(self._bytes)) - written):
                data = xml_bytes(self._xml[name]) if name in self._dirty else self._bytes[name]
                z.writestr(zipfile.ZipInfo(name, date_time=_dt.datetime.now().timetuple()[:6]), data,
                           compress_type=zipfile.ZIP_DEFLATED)
        with zipfile.ZipFile(tmp) as z:
            bad = z.testzip()
            if bad:
                raise SystemExit(f"zip test failed at {bad}")



# ---------------------------------------------------------------- colour resolution
SYS = {"windowText": "000000", "window": "FFFFFF", "btnFace": "F0F0F0", "btnText": "000000", "highlight": "0078D7",
       "highlightText": "FFFFFF", "grayText": "6D6D6D", "menuText": "000000", "captionText": "000000"}

_CSS = {
    "aliceblue": "F0F8FF", "antiquewhite": "FAEBD7", "aqua": "00FFFF", "aquamarine": "7FFFD4", "azure": "F0FFFF",
    "beige": "F5F5DC", "bisque": "FFE4C4", "black": "000000", "blanchedalmond": "FFEBCD", "blue": "0000FF",
    "blueviolet": "8A2BE2", "brown": "A52A2A", "burlywood": "DEB887", "cadetblue": "5F9EA0", "chartreuse": "7FFF00",
    "chocolate": "D2691E", "coral": "FF7F50", "cornflowerblue": "6495ED", "cornsilk": "FFF8DC", "crimson": "DC143C",
    "cyan": "00FFFF", "darkblue": "00008B", "darkcyan": "008B8B", "darkgoldenrod": "B8860B", "darkgray": "A9A9A9",
    "darkgreen": "006400", "darkgrey": "A9A9A9", "darkkhaki": "BDB76B", "darkmagenta": "8B008B",
    "darkolivegreen": "556B2F", "darkorange": "FF8C00", "darkorchid": "9932CC", "darkred": "8B0000",
    "darksalmon": "E9967A", "darkseagreen": "8FBC8F", "darkslateblue": "483D8B", "darkslategray": "2F4F4F",
    "darkturquoise": "00CED1", "darkviolet": "9400D3", "deeppink": "FF1493", "deepskyblue": "00BFFF",
    "dimgray": "696969", "dodgerblue": "1E90FF", "firebrick": "B22222", "floralwhite": "FFFAF0",
    "forestgreen": "228B22", "fuchsia": "FF00FF", "gainsboro": "DCDCDC", "ghostwhite": "F8F8FF", "gold": "FFD700",
    "goldenrod": "DAA520", "gray": "808080", "grey": "808080", "green": "008000", "greenyellow": "ADFF2F",
    "honeydew": "F0FFF0", "hotpink": "FF69B4", "indianred": "CD5C5C", "indigo": "4B0082", "ivory": "FFFFF0",
    "khaki": "F0E68C", "lavender": "E6E6FA", "lavenderblush": "FFF0F5", "lawngreen": "7CFC00",
    "lemonchiffon": "FFFACD", "lightblue": "ADD8E6", "lightcoral": "F08080", "lightcyan": "E0FFFF",
    "lightgoldenrodyellow": "FAFAD2", "lightgray": "D3D3D3", "lightgreen": "90EE90", "lightpink": "FFB6C1",
    "lightsalmon": "FFA07A", "lightseagreen": "20B2AA", "lightskyblue": "87CEFA", "lightslategray": "778899",
    "lightsteelblue": "B0C4DE", "lightyellow": "FFFFE0", "lime": "00FF00", "limegreen": "32CD32", "linen": "FAF0E6",
    "magenta": "FF00FF", "maroon": "800000", "mediumaquamarine": "66CDAA", "mediumblue": "0000CD",
    "mediumorchid": "BA55D3", "mediumpurple": "9370DB", "mediumseagreen": "3CB371", "mediumslateblue": "7B68EE",
    "mediumspringgreen": "00FA9A", "mediumturquoise": "48D1CC", "mediumvioletred": "C71585",
    "midnightblue": "191970", "mintcream": "F5FFFA", "mistyrose": "FFE4E1", "moccasin": "FFE4B5",
    "navajowhite": "FFDEAD", "navy": "000080", "oldlace": "FDF5E6", "olive": "808000", "olivedrab": "6B8E23",
    "orange": "FFA500", "orangered": "FF4500", "orchid": "DA70D6", "palegoldenrod": "EEE8AA", "palegreen": "98FB98",
    "paleturquoise": "AFEEEE", "palevioletred": "DB7093", "papayawhip": "FFEFD5", "peachpuff": "FFDAB9",
    "peru": "CD853F", "pink": "FFC0CB", "plum": "DDA0DD", "powderblue": "B0E0E6", "purple": "800080",
    "red": "FF0000", "rosybrown": "BC8F8F", "royalblue": "4169E1", "saddlebrown": "8B4513", "salmon": "FA8072",
    "sandybrown": "F4A460", "seagreen": "2E8B57", "seashell": "FFF5EE", "sienna": "A0522D", "silver": "C0C0C0",
    "skyblue": "87CEEB", "slateblue": "6A5ACD", "slategray": "708090", "snow": "FFFAFA", "springgreen": "00FF7F",
    "steelblue": "4682B4", "tan": "D2B48C", "teal": "008080", "thistle": "D8BFD8", "tomato": "FF6347",
    "turquoise": "40E0D0", "violet": "EE82EE", "wheat": "F5DEB3", "white": "FFFFFF", "whitesmoke": "F5F5F5",
    "yellow": "FFFF00", "yellowgreen": "9ACD32"}


def preset_hex(name):
    n = name.lower()
    for a_, b_ in (("dk", "dark"), ("lt", "light"), ("med", "medium")):
        if n.startswith(a_) and not n.startswith(b_):
            n = b_ + n[len(a_):]
    return _CSS.get(n)


def _hsl(rgb):
    import colorsys
    r, g, b = (v / 255.0 for v in rgb)
    h, l_, s = colorsys.rgb_to_hls(r, g, b)
    return h, s, l_


def _rgb_from_hsl(h, s, l_):
    import colorsys
    return [v * 255.0 for v in colorsys.hls_to_rgb(h % 1.0, min(max(s, 0), 1), min(max(l_, 0), 1))]


def _lin(v):
    v = v / 255.0
    return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4


def _enc(v):
    v = min(max(v, 0.0), 1.0)
    return 255.0 * (12.92 * v if v <= 0.0031308 else 1.055 * v ** (1 / 2.4) - 0.055)


def base_hex(el, theme):
    """Base colour of a colour element before transforms, or None (placeholder colour phClr / unknown)."""
    tag = ln(el)
    if tag == "srgbClr":
        value = el.get('val', '')
        return value.upper() if re.fullmatch(r'[a-fA-F0-9]{6}', value) else None
    if tag == "schemeClr":
        colours, cmap = theme
        name = el.get("val")
        name = cmap.get(name, name)
        return colours.get(name)
    if tag == "prstClr":
        return preset_hex(el.get("val", ""))
    if tag == "sysClr":
        return (el.get('lastClr') or '').upper() or None
    if tag == "scrgbClr":
        return "".join(f"{int(round(_enc(int(el.get(k, 0)) / 100000))):02X}" for k in ("r", "g", "b"))
    if tag == "hslClr":
        h = int(el.get("hue", 0)) / 21600000.0
        return "".join(f"{int(round(v)):02X}" for v in _rgb_from_hsl(h, int(el.get("sat", 0)) / 1e5,
                                                                      int(el.get("lum", 0)) / 1e5))
    return None


MOD_TAGS = {"lumMod", "lumOff", "satMod", "satOff", "hueMod", "hueOff", "hue", "sat", "lum", "tint", "shade", "comp",
            "inv", "gray", "red", "green", "blue", "redMod", "greenMod", "blueMod", "redOff", "greenOff", "blueOff"}
ALPHA_TAGS = {"alpha", "alphaMod", "alphaOff"}


def resolve(el, theme):
    """(hex, alpha or None, approx flag) of a colour element: base colour + its transforms in document order.
    tint / shade are applied in linear RGB, the HSL transforms in sRGB (PowerPoint's behaviour is approximated)."""
    base = base_hex(el, theme)
    if base is None:
        return None, None, True
    rgb = [int(base[i:i + 2], 16) * 1.0 for i in (0, 2, 4)]
    alpha, approx = None, False
    for m in el:
        t = ln(m)
        v = int(m.get("val", "0")) if m.get("val") is not None else 0
        if t == "alpha":
            alpha = v / 1e5
        elif t == "alphaMod":
            alpha = (1.0 if alpha is None else alpha) * v / 1e5
        elif t == "alphaOff":
            alpha = min(max((1.0 if alpha is None else alpha) + v / 1e5, 0), 1)
        elif t in ("lumMod", "lumOff", "satMod", "satOff", "hueMod", "hueOff", "hue", "sat", "lum"):
            h, s, l_ = _hsl(rgb)
            if t == "lumMod":
                l_ *= v / 1e5
            elif t == "lumOff":
                l_ += v / 1e5
            elif t == "satMod":
                s *= v / 1e5
            elif t == "satOff":
                s += v / 1e5
            elif t == "hueMod":
                h *= v / 1e5
            elif t == "hueOff":
                h += v / 21600000.0
            elif t == "hue":
                h = v / 21600000.0
            elif t == "sat":
                s = v / 1e5
            elif t == "lum":
                l_ = v / 1e5
            rgb = _rgb_from_hsl(h, s, l_)
            approx = True
        elif t == "tint":
            rgb = [_enc(1 - (1 - _lin(c)) * v / 1e5) for c in rgb]
            approx = True
        elif t == "shade":
            rgb = [_enc(_lin(c) * v / 1e5) for c in rgb]
            approx = True
        elif t == "inv":
            rgb = [255 - c for c in rgb]
        elif t == "comp":
            h, s, l_ = _hsl(rgb)
            rgb = _rgb_from_hsl(h + 0.5, s, l_)
        elif t == "gray":
            g = 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]
            rgb = [g, g, g]
        elif t in ("red", "green", "blue"):
            rgb["rgb".index(t[0])] = _enc(v / 1e5)
        elif t in ("redMod", "greenMod", "blueMod"):
            i = "rgb".index(t[0])
            rgb[i] = _enc(_lin(rgb[i]) * v / 1e5)
        elif t in ("redOff", "greenOff", "blueOff"):
            i = "rgb".index(t[0])
            rgb[i] = _enc(_lin(rgb[i]) + v / 1e5)
        else:
            approx = True
    hexv = "".join(f"{int(round(min(max(c, 0), 255))):02X}" for c in rgb)
    return hexv, alpha, approx


def has_transforms(el):
    return any(ln(m) in MOD_TAGS for m in el)


def set_colour(el, hexv, keep_alpha=None):
    """Replace a colour element by <a:srgbClr val=hexv> (transforms dropped); keep_alpha = alpha 0-1 to write or
    None. Returns the new (or reused) element."""
    hexv = hexv.upper()
    if ln(el) == "srgbClr":
        for m in list(el):
            el.remove(m)
        el.set("val", hexv)
        new = el
    else:
        new = etree.Element(qa("srgbClr"), val=hexv)
        el.addprevious(new)
        el.getparent().remove(el)
    if keep_alpha is not None:
        etree.SubElement(new, qa("alpha"), val=str(int(round(keep_alpha * 1e5))))
    return new


def drop_alpha(el):
    n = 0
    for m in list(el):
        if ln(m) in ALPHA_TAGS:
            el.remove(m)
            n += 1
    return n


# ---------------------------------------------------------------- roles and owners
def role_of(el):
    """Role of a colour element from its ancestors (see module docstring)."""
    names = []
    p = el.getparent()
    while p is not None and p.tag not in OWNER_QN and ln(p) not in ("ser", "dPt", "chartSpace", "cSld", "txPr",
                                                                    "spTree"):
        names.append(ln(p))
        p = p.getparent()
    s = set(names)
    if s & {"effectLst", "effectDag"}:
        return "effect"
    for k, r in (("fillRef", "style-fill"), ("lnRef", "style-line"), ("effectRef", "style-effect"),
                 ("fontRef", "style-font")):
        if k in s:
            return r
    if s & {"duotone", "clrChange", "blip"}:
        return "blip"
    if s & {"rPr", "defRPr", "endParaRPr"}:
        if "highlight" in s:
            return "text-highlight"
        if "ln" in s:
            return "text-line"
        if "gs" in s:
            return "text-grad"
        return "text"
    if "buClr" in s:
        return "bullet"
    if "tcPr" in s:
        return "table-line" if s & {"lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr"} else "table-fill"
    if "gs" in s:
        return "lgrad" if "ln" in s else "grad"
    if "ln" in s:
        return "line"
    if "pattFill" in s:
        return "patt"
    if s & {"bgPr", "bgRef", "bg"}:
        return "background"
    if "grpSpPr" in s:
        return "group-fill"
    return "fill"


def cnv(owner):
    """(id, name) of a slide shape element."""
    if owner is None:
        return None, None
    c = owner.find("./*/p:cNvPr", NS)
    if c is None:
        return None, None
    return c.get("id"), c.get("name", "")


def owner_chain(el):
    """[(tag, id, name), ...] from the innermost owner shape outwards (groups included); charts: series / point."""
    out = []
    p = el.getparent()
    while p is not None:
        if p.tag in OWNER_QN:
            i, n = cnv(p)
            out.append((ln(p), i, n))
        elif p.tag in (C + "ser", C + "dPt"):
            idx = p.find("c:idx", NS)
            name = "".join(p.xpath("./c:tx//c:v/text()", namespaces=NS)) if ln(p) == "ser" else ""
            out.append((ln(p), idx.get("val") if idx is not None else None, name))
        elif ln(p) == "bg" and p.tag == P + "bg":
            out.append(("bg", None, "slide background"))
        p = p.getparent()
    return out


def owner_of(el):
    p = el.getparent()
    while p is not None and p.tag not in OWNER_QN:
        p = p.getparent()
    return p


# ---------------------------------------------------------------- geometry
def _xfrm(x):
    if x is None:
        return None
    o, e = x.find("a:off", NS), x.find("a:ext", NS)
    if o is None or e is None:
        return None
    r = [int(o.get("x")), int(o.get("y")), int(e.get("cx")), int(e.get("cy"))]
    co, ce = x.find("a:chOff", NS), x.find("a:chExt", NS)
    if co is not None and ce is not None:
        r += [int(co.get("x")), int(co.get("y")), int(ce.get("cx")), int(ce.get("cy"))]
    else:
        r += r[:4]
    return r


def shape_boxes(slide_root):
    """{owner element: (x0, y0, x1, y1) in slide EMU} for every sp / cxnSp / pic / graphicFrame / grpSp."""
    out = {}
    tree = slide_root.find(".//p:cSld/p:spTree", NS)
    if tree is None:
        return out

    from layout.layout_core import Item, Affine, group_child_transform

    def walk(node, transform):
        for ch in node:
            if ch.tag in OWNER_QN:
                bounds = Item(ch, transform, ch, 0, None).bbox
                if bounds is not None:
                    out[ch] = bounds
                if ch.tag == P + 'grpSp':
                    walk(ch, transform * group_child_transform(ch))

    walk(tree, Affine())
    return out


def box_cm(bb):
    return [round(v / EMU_CM, 3) for v in bb] if bb else None


# ---------------------------------------------------------------- colour uses
class Use:
    __slots__ = ("el", "role", "part", "slide", "chain", "owner", "box", "hex", "alpha", "approx", "src")

    def describe(self):
        tag, i, n = self.chain[0] if self.chain else ("", None, "")
        return f"s{self.slide} {tag}#{i} '{n}' {self.role}"


def colour_uses(deck, slide_no, part, boxes=None, host_slide=None):
    """All colour elements of a slide (or chart) part. Theme of the host slide is used for chart parts."""
    root = deck.xml(part)
    theme = deck.part_theme(host_slide or part, part)
    if boxes is None:
        boxes = shape_boxes(root) if "slides/slide" in part else {}
    uses = []
    for el in root.iter(*COLOUR_QN):
        if el.getparent() is not None and el.getparent().tag in COLOUR_QN:
            continue
        u = Use()
        u.el, u.part, u.slide = el, part, slide_no
        u.role = role_of(el)
        u.chain = owner_chain(el)
        u.owner = owner_of(el)
        u.box = boxes.get(u.owner) if u.owner is not None else None
        u.hex, u.alpha, u.approx = resolve(el, theme)
        u.src = ln(el) + (":" + el.get("val", "") if ln(el) != "srgbClr" else "") + ("+mods" if has_transforms(el) else "")
        uses.append(u)
    return uses


def deck_parts(deck, slides=None):
    """[(slide_no, part, host_slide)] for the selected slides and their charts."""
    out = []
    for n, part in deck.slides():
        if slides is not None and n not in slides:
            continue
        out.append((n, part, part))
        for ch in deck.charts_of(part):
            if not deck.has(ch):
                raise ValueError(f'missing chart part: {ch}')
            out.append((n, ch, part))
    return out


# ---------------------------------------------------------------- exceptions and selectors
EXC_KINDS = ("alpha", "effects", "gradient", "faces", "picture_alpha")


def load_exceptions(profile, extra=()):
    """(structured entries, free-text entries) from profile colour.alpha_exceptions plus extra entries."""
    raw = list((profile.get("colour") or {}).get("alpha_exceptions") or []) + list(extra or [])
    structured, free = [], []
    for e in raw:
        if isinstance(e, dict):
            ee = dict(e)
            if set(ee) - {'slide','id','shape','keep','binding','scope','opacity','roles'}:
                raise ValueError(f'unknown exception selector: {e}')
            if not ee.get('keep') or not set(ee['keep']) <= set(EXC_KINDS):
                raise ValueError(f'invalid exception kinds: {e}')
            if not any(ee.get(k) for k in ('slide','shape','id','binding')):
                raise ValueError(f'empty exception selector: {e}')
            sl = ee.get("slide")
            ee["slide"] = None if sl in (None, "*") else ([int(sl)] if isinstance(sl, (int, str)) else [int(x) for x in sl])
            ids = ee.get("id")
            ee["id"] = None if ids is None else ([str(ids)] if isinstance(ids, (int, str)) else [str(x) for x in ids])
            ee["shape"] = re.compile(ee["shape"]) if ee.get("shape") else None
            ee["keep"] = list(ee.get("keep") or EXC_KINDS)
            structured.append(ee)
        else:
            free.append(str(e))
    return structured, free


def excepted(excs, slide_no, chain, kind, role=None):
    """The first exception entry covering (slide, owner chain, kind), or None."""
    for e in excs:
        if e.get('binding') and not e.get('bound'):
            continue
        if kind not in e['keep'] or (e.get('roles') and role not in e['roles']):
            continue
        if e["slide"] is not None and slide_no not in e["slide"]:
            continue
        if e["shape"] is None and e["id"] is None:
            return e
        for _, i, n in chain:
            if ((e['id'] is None or i in e['id']) and
                    (e['shape'] is None or (n and e['shape'].search(n)))):
                return e
    return None


def parse_selector(s):
    """'3' | '3:regex' | '*:regex' -> (slide or None, compiled regex or None)."""
    if ":" in s:
        a_, b_ = s.split(":", 1)
    else:
        a_, b_ = s, ""
    return (None if a_ in ("*", "") else int(a_)), (re.compile(b_) if b_ else None)


def selected(selectors, slide_no, chain):
    for sl, rx in selectors:
        if sl is not None and sl != slide_no:
            continue
        if rx is None:
            return True
        if any(n and rx.search(n) for _, _, n in chain):
            return True
    return False


def slide_set(spec):
    """'1,3-5' -> {1, 3, 4, 5}; None -> None."""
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


def dist(a, b):
    return math.hypot(a[0] - b[0], a[1] - b[1])
