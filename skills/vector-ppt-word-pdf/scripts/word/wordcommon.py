"""Shared code of the Word scripts in scripts/word/ (imported, not run).

* namespaces and element helpers;
* Package: checked DOCX ZIP, exclusive staged save, changed XML encoded as UTF-8 and untouched parts kept byte-for-byte;
* StyleSheet: style inheritance resolved to the bottom (docDefaults -> table style -> numbering level -> paragraph
  style chain -> character style chain -> direct formatting), theme fonts resolved;
* Numbering: list levels and approximate list labels;
* fields: complex (fldChar/instrText) and simple (fldSimple) fields of a story in document order;
* paragraph text in the accept-all and the reject-all view (math text included, text boxes excluded);
* a heuristic paragraph classifier for inspection only (word_unify requires explicit roles);
* the Windows font lookup (HKLM and HKCU font registry, via ../prep_word_svgs.py) used by the math checks.

Profile values are read with house_profile.load_profile (scripts/); this module only adds the path.
"""
import copy
import datetime as _dt
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

SCRIPTS = Path(__file__).resolve().parent.parent
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))
from house_profile import load_profile  # noqa: E402,F401  (re-exported)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
REL_FOOTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
CT_FOOTER = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"


def q(tag):
    return f"{{{W}}}{tag}"


def mq(tag):
    return f"{{{M}}}{tag}"


MC_FALLBACK = f"{{{MC}}}Fallback"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def ln(e):
    """Local name of an element ('' for comments / processing instructions)."""
    return etree.QName(e).localname if isinstance(e.tag, str) else ""


def wval(e, default=None):
    if e is None:
        return default
    v = e.get(q("val"))
    return default if v is None else v


def onoff(e):
    """Value of an on/off element: None if absent, else True/False."""
    if e is None:
        return None
    return e.get(q("val")) not in ("0", "false", "off", "none")


def nearest_p(e):
    return next(e.iterancestors(q("p")), None)


def in_fallback(e):
    return any(a.tag == MC_FALLBACK for a in e.iterancestors())


def in_textbox(e):
    return any(a.tag == q("txbxContent") for a in e.iterancestors())


def ancestors_ln(e):
    return [ln(a) for a in e.iterancestors()]


DEL_ANC = ("del", "moveFrom")
INS_ANC = ("ins", "moveTo")

# ------------------------------------------------------------------------------------------------ package


class Package:
    """The docx zip: raw bytes of every part, parsed trees on demand, original entries kept for writing."""

    def __init__(self, path):
        from word_safety import Docx
        self.path = Path(path)
        self.checked = Docx(path)
        self.infos, self.raw = self.checked.infos, self.checked.raw
        self.trees = {}
        self.dirty = set()
        self.new_parts = {}  # name -> bytes, appended at the end

    def names(self):
        return [i.filename for i in self.infos] + list(self.new_parts)

    def has(self, name):
        return name in self.raw or name in self.new_parts

    def xml(self, name):
        if name not in self.trees:
            from word_safety import xml
            self.trees[name] = xml(self.raw[name] if name in self.raw else self.new_parts[name])
        return self.trees[name]

    def touch(self, name):
        self.dirty.add(name)

    def serialize(self, name):
        from word_safety import dump
        return dump(self.trees[name])

    def add_part(self, name, data):
        if name.casefold() in {p.casefold() for p in self.names()}:
            raise ValueError(f'part already exists: {name}')
        self.new_parts[name] = data

    def save(self, dst):
        from word_safety import outputs
        with outputs([dst]) as (stage,):
            self.checked.write(stage, self.new_parts | {n: self.serialize(n) for n in self.dirty})

    # relationships of a part --------------------------------------------------------------------
    @staticmethod
    def rels_name(part):
        p = Path(part)
        return str(p.parent / "_rels" / (p.name + ".rels")).replace("\\", "/")

    def rels(self, part="word/document.xml"):
        name = self.rels_name(part)
        out = {}
        if name in self.raw:
            for r in self.xml(name):
                out[r.get("Id")] = (r.get("Type"), r.get("Target"), r.get("TargetMode"))
        return out

    def add_rel(self, part, rtype, target, external=False):
        name = self.rels_name(part)
        root = self.xml(name)
        ids = {r.get("Id") for r in root}
        n = 1
        while f"rId{n}" in ids:
            n += 1
        rid = f"rId{n}"
        e = etree.SubElement(root, f"{{{PKG_REL}}}Relationship")
        e.set("Id", rid)
        e.set("Type", rtype)
        e.set("Target", target)
        if external:
            e.set("TargetMode", "External")
        self.touch(name)
        return rid


# ------------------------------------------------------------------------------------------------ properties

TOGGLES = ("b", "i", "caps", "smallCaps", "strike", "dstrike", "vanish", "emboss", "imprint", "outline", "shadow")


def rpr_layer(rpr):
    """Character properties set in one rPr element."""
    out = {}
    if rpr is None:
        return out
    for c in rpr:
        n = ln(c)
        if n == "rFonts":
            for k, v in c.attrib.items():
                out["font." + etree.QName(k).localname] = v
        elif n in TOGGLES or n in ("bCs", "iCs", "noProof", "webHidden", "specVanish"):
            out[n] = onoff(c)
        elif n == "u":
            out["u"] = wval(c, "single")
        elif n == "vertAlign":
            out["vertAlign"] = wval(c)
        elif n in ("sz", "szCs"):
            try:
                out[n] = float(wval(c)) / 2
            except (TypeError, ValueError):
                pass
        elif n == "color":
            v = (c.get(q("val")) or "").upper()
            if c.get(q("themeColor")):
                v += "/" + c.get(q("themeColor"))
            out["color"] = v
        elif n in ("highlight", "position", "spacing", "kern", "w", "rStyle", "lang"):
            out[n] = wval(c)
        elif n == "shd":
            out["shd"] = c.get(q("fill"))
    return out


PONOFF = ("keepNext", "keepLines", "pageBreakBefore", "widowControl", "snapToGrid", "contextualSpacing",
          "suppressLineNumbers", "suppressAutoHyphens", "adjustRightInd", "mirrorIndents")


def ppr_layer(ppr):
    """Paragraph properties set in one pPr element ('_fl_reset' marks an ind that sets firstLine/hanging)."""
    out = {}
    if ppr is None:
        return out
    for c in ppr:
        n = ln(c)
        if n == "pStyle":
            out["style"] = wval(c)
        elif n == "spacing":
            for k, v in c.attrib.items():
                out["sp." + etree.QName(k).localname] = v
        elif n == "ind":
            ks = {etree.QName(k).localname: v for k, v in c.attrib.items()}
            if "firstLine" in ks or "hanging" in ks or "firstLineChars" in ks or "hangingChars" in ks:
                out["_fl_reset"] = True
            for k, v in ks.items():
                k = {"start": "left", "end": "right", "startChars": "leftChars", "endChars": "rightChars"}.get(k, k)
                out["ind." + k] = v
        elif n in PONOFF:
            out[n] = onoff(c)
        elif n in ("jc", "outlineLvl", "textAlignment"):
            out[n] = wval(c)
        elif n == "numPr":
            ni, il = c.find(q("numId")), c.find(q("ilvl"))
            out["numPr"] = f"{wval(ni, '?')}/{wval(il, '0')}"
        elif n == "tabs":
            out["tabs"] = ";".join(f"{wval(t)}{'/' + t.get(q('leader')) if t.get(q('leader')) else ''}@{t.get(q('pos'))}"
                                   for t in c.findall(q("tab")))
        elif n in ("pBdr", "framePr"):
            out[n] = "set"
        elif n == "shd":
            out["shd"] = c.get(q("fill"))
    return out


def merge_p(eff, layer):
    layer = dict(layer)
    if layer.pop("_fl_reset", False):
        for k in ("ind.firstLine", "ind.hanging", "ind.firstLineChars", "ind.hangingChars"):
            eff.pop(k, None)
    eff.update(layer)


class Numbering:
    def __init__(self, root):
        self.root = root
        self.abs, self.num = {}, {}
        if root is None:
            return
        for a in root.findall(q("abstractNum")):
            self.abs[a.get(q("abstractNumId"))] = a
        for n in root.findall(q("num")):
            an = n.find(q("abstractNumId"))
            self.num[n.get(q("numId"))] = (wval(an), n)

    def level(self, num_id, ilvl):
        """(abstractNumId, lvl element) or None; numId 0 means 'no numbering'."""
        if num_id in (None, "0", "?") or num_id not in self.num:
            return None
        an, n = self.num[num_id]
        ov = n.find(f"{q('lvlOverride')}[@{q('ilvl')}='{ilvl}']/{q('lvl')}")
        if ov is not None:
            return an, ov
        a = self.abs.get(an)
        if a is None:
            return None
        sl = a.find(q("numStyleLink"))
        if sl is not None:  # list defined through a numbering style: not followed
            return an, a.find(f"{q('lvl')}[@{q('ilvl')}='{ilvl}']")
        return an, a.find(f"{q('lvl')}[@{q('ilvl')}='{ilvl}']")


def _roman(n):
    vals = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
            (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
    out = ""
    for v, s in vals:
        while n >= v:
            out += s
            n -= v
    return out


def format_number(n, fmt):
    if fmt in ("lowerLetter", "upperLetter"):
        s = ""
        k = n
        while k > 0:
            k, r = divmod(k - 1, 26)
            s = chr(97 + r) + s
        return s.upper() if fmt == "upperLetter" else s
    if fmt in ("lowerRoman", "upperRoman"):
        s = _roman(n)
        return s.upper() if fmt == "upperRoman" else s
    if fmt == "bullet":
        return "•"
    return str(n)


class StyleSheet:
    """Styles of one document with inheritance resolved to the bottom."""

    def __init__(self, styles_root, theme_root=None, numbering_root=None):
        self.root = styles_root
        self.by_id, self.by_name = {}, {}
        self.default = {}
        for s in styles_root.findall(q("style")):
            sid = s.get(q("styleId"))
            self.by_id[sid] = s
            nm = s.find(q("name"))
            if nm is not None:
                self.by_name.setdefault(wval(nm, "").lower(), sid)
            if s.get(q("default")) in ("1", "true", "on"):
                self.default.setdefault(s.get(q("type")), sid)
        dd = styles_root.find(q("docDefaults"))
        self.dd_r = rpr_layer(dd.find(f"{q('rPrDefault')}/{q('rPr')}")) if dd is not None else {}
        self.dd_p = ppr_layer(dd.find(f"{q('pPrDefault')}/{q('pPr')}")) if dd is not None else {}
        self.theme = {}
        if theme_root is not None:
            for tag, pre in (("majorFont", "major"), ("minorFont", "minor")):
                f = theme_root.find(f".//{{{A}}}{tag}")
                if f is not None:
                    for slot, sub in (("latin", "HAnsi"), ("ea", "EastAsia"), ("cs", "Bidi")):
                        e = f.find(f"{{{A}}}{slot}")
                        if e is not None:
                            self.theme[pre + sub] = e.get("typeface")
        self.numbering = Numbering(numbering_root)

    def name(self, sid):
        s = self.by_id.get(sid)
        nm = s.find(q("name")) if s is not None else None
        return wval(nm, sid) if nm is not None else (sid or "")

    def sid(self, name):
        return self.by_name.get(name.lower())

    def stype(self, sid):
        s = self.by_id.get(sid)
        return s.get(q("type")) if s is not None else None

    def chain(self, sid):
        out, seen = [], set()
        while sid and sid in self.by_id and sid not in seen:
            seen.add(sid)
            out.append(self.by_id[sid])
            sid = wval(self.by_id[sid].find(q("basedOn")))
        return list(reversed(out))

    def para_style(self, p):
        ps = p.find(f"{q('pPr')}/{q('pStyle')}")
        sid = wval(ps)
        return sid if sid in self.by_id else self.default.get("paragraph")

    @staticmethod
    def table_style(p):
        t = next(p.iterancestors(q("tbl")), None)
        if t is None:
            return None
        return wval(t.find(f"{q('tblPr')}/{q('tblStyle')}"))

    def table_style_id(self, p):
        if next(p.iterancestors(q("tbl")), None) is None:
            return None
        ts = self.table_style(p)
        return ts if ts in self.by_id else self.default.get("table")

    # paragraph -------------------------------------------------------------------------------------
    def eff_para(self, p):
        """Effective paragraph properties and the source of each."""
        eff = dict(self.dd_p)
        src = {k: "docDefaults" for k in eff}
        ts = self.table_style_id(p)
        if ts:
            for s in self.chain(ts):
                lay = ppr_layer(s.find(q("pPr")))
                merge_p(eff, lay)
                src.update({k: "tblStyle" for k in lay if not k.startswith("_")})
        direct = ppr_layer(p.find(q("pPr")))
        sid = direct.get("style") if direct.get("style") in self.by_id else self.default.get("paragraph")
        layers = [(s.get(q("styleId")), ppr_layer(s.find(q("pPr")))) for s in self.chain(sid)]
        numpr = direct.get("numPr") or next((l["numPr"] for _, l in reversed(layers) if "numPr" in l), None)
        lv = None
        if numpr:
            nid, il = numpr.split("/")
            lv = self.numbering.level(nid, il)
        if lv and lv[1] is not None:
            lay = ppr_layer(lv[1].find(q("pPr")))
            merge_p(eff, lay)
            src.update({k: "numbering" for k in lay if not k.startswith("_")})
        for s_id, lay in layers:
            merge_p(eff, lay)
            src.update({k: "style:" + self.name(s_id) for k in lay if not k.startswith("_")})
        d2 = {k: v for k, v in direct.items() if k != "style"}
        merge_p(eff, d2)
        src.update({k: "direct" for k in d2 if not k.startswith("_")})
        eff["style"] = self.name(sid)
        eff["styleId"] = sid
        if numpr and lv:
            eff["numPr"] = numpr
        else:
            eff.pop("numPr", None)
        return eff, src

    # runs ----------------------------------------------------------------------------------------
    def base_run(self, p):
        """Character properties a run of paragraph p gets before its own rPr / character style."""
        eff = dict(self.dd_r)
        ts = self.table_style_id(p)
        if ts:
            for s in self.chain(ts):
                eff.update(rpr_layer(s.find(q("rPr"))))
        for s in self.chain(self.para_style(p)):
            eff.update(rpr_layer(s.find(q("rPr"))))
        return eff

    def char_style_layer(self, rpr):
        out = {}
        rs = wval(rpr.find(q("rStyle"))) if rpr is not None else None
        if rs:
            for s in self.chain(rs):
                out.update(rpr_layer(s.find(q("rPr"))))
        return out

    def eff_run(self, base, r):
        rpr = r.find(q("rPr"))
        eff = dict(base)
        eff.update(self.char_style_layer(rpr))
        eff.update(rpr_layer(rpr))
        return eff

    def semantic(self, r):
        """Run-level character formatting only (direct, else character style): what the author set on the text."""
        rpr = r.find(q("rPr"))
        eff = self.char_style_layer(rpr)
        eff.update(rpr_layer(rpr))
        if rpr is not None and rpr.find(q("rStyle")) is not None:
            eff["rStyleName"] = self.name(wval(rpr.find(q("rStyle"))))
        return eff

    def font(self, eff, slot="ascii"):
        f = eff.get("font." + slot)
        if not f and eff.get(f"font.{slot}Theme"):
            t = eff[f"font.{slot}Theme"]
            key = ("major" if t.startswith("major") else "minor") + (
                "EastAsia" if "EastAsia" in t else "Bidi" if "Bidi" in t else "HAnsi")
            f = (self.theme.get(key) or "?") + "(theme)"
        return f


# ------------------------------------------------------------------------------------------------ text

def body_paragraphs(doc_root):
    """Paragraphs of the main story in document order (table cells included; text boxes and VML fallbacks not)."""
    body = doc_root.find(q("body"))
    return [p for p in body.iter(q("p")) if not in_textbox(p) and not in_fallback(p)]


def story_paragraphs(root):
    return [p for p in root.iter(q("p")) if not in_textbox(p) and not in_fallback(p)]


def own(e, p):
    return nearest_p(e) is p and not in_fallback(e)


def own_runs(p, include_deleted=True):
    for r in p.iter(q("r")):
        if nearest_p(r) is not p or in_fallback(r):
            continue
        if not include_deleted and any(a in DEL_ANC for a in ancestors_ln(r)):
            continue
        yield r


def sym_char(e):
    try:
        v = int(e.get(q("char")) or "", 16)
        return chr(v - 0xF000) if v >= 0xF000 else chr(v)
    except ValueError:
        return "￼"


TEXT_TAGS = {q("t"), q("delText"), q("tab"), q("ptab"), q("br"), q("cr"), q("noBreakHyphen"), q("softHyphen"),
             q("sym"), mq("t")}


def para_items(p, view="accept"):
    """Visible items of paragraph p in document order: (char string, element). view: 'accept' | 'reject'."""
    out = []
    for e in p.iter():
        if e.tag not in TEXT_TAGS:
            continue
        if nearest_p(e) is not p or in_fallback(e):
            continue
        anc = ancestors_ln(e)
        if view == "accept":
            if e.tag == q("delText") or any(a in DEL_ANC for a in anc):
                continue
        else:
            if any(a in INS_ANC for a in anc):
                continue
        t = e.tag
        if t in (q("t"), q("delText"), mq("t")):
            s = e.text or ""
        elif t in (q("tab"), q("ptab")):
            if ln(e.getparent()) == "tabs":
                continue
            s = "\t"
        elif t == q("br"):
            s = "" if e.get(q("type")) in ("page", "column") else "\n"
        elif t == q("cr"):
            s = "\n"
        elif t == q("noBreakHyphen"):
            s = "‑"
        elif t == q("softHyphen"):
            s = "­"
        else:
            s = sym_char(e)
        if s:
            out.append((s, e))
    return out


def para_text(p, view="accept", math=True):
    return "".join(s for s, e in para_items(p, view) if math or e.tag != mq("t"))


def has_picture(p):
    for e in p.iter(q("drawing"), q("pict"), q("object")):
        if nearest_p(e) is p and not in_fallback(e):
            return True
    return False


def math_of(p):
    """(inline oMath elements, display oMathPara elements) owned by p."""
    inline, display = [], []
    for e in p.iter(mq("oMathPara")):
        if nearest_p(e) is p and not in_fallback(e):
            display.append(e)
    for e in p.iter(mq("oMath")):
        if nearest_p(e) is p and not in_fallback(e) and not any(a.tag == mq("oMathPara") for a in e.iterancestors()):
            inline.append(e)
    return inline, display


TALL_MATH = ("f", "nary", "rad", "m", "eqArr", "limLow", "limUpp", "groupChr", "box", "borderBox", "bar")


# ------------------------------------------------------------------------------------------------ fields

@dataclass
class Field:
    kind: str                     # 'complex' | 'simple'
    instr: str = ""
    para: object = None           # paragraph holding the field start
    code_runs: list = field(default_factory=list)
    result_runs: list = field(default_factory=list)
    element: object = None        # fldSimple element
    begin_run: object = None

    @property
    def ftype(self):
        s = self.instr.strip()
        m = re.match(r"(\w+)", s)
        if not m:
            return ""
        t = m.group(1).upper()
        return "REF" if t.startswith("_REF") else t

    def result_text(self):
        out = []
        for r in self.result_runs:
            if any(a in DEL_ANC for a in ancestors_ln(r)):
                continue
            out.append("".join(t.text or "" for t in r.iter(q("t"))))
        return "".join(out)


def scan_fields(root):
    """All fields of a story in document order (text boxes and fallbacks skipped). Also returns, for every run,
    the innermost field whose result it belongs to (run -> Field) and the field whose code it carries."""
    fields, result_of, code_of = [], {}, {}
    stack = []
    for e in root.iter(q("r"), q("fldSimple")):
        if in_textbox(e) or in_fallback(e):
            continue
        if e.tag == q("fldSimple"):
            f = Field("simple", instr=e.get(q("instr")) or "", para=nearest_p(e), element=e)
            f.result_runs = [r for r in e.iter(q("r")) if not in_textbox(r)]
            fields.append(f)
            for r in f.result_runs:
                result_of[r] = f
            continue
        r = e
        if any(a.tag == q("fldSimple") for a in r.iterancestors()):
            continue  # handled with its fldSimple
        fc = r.find(q("fldChar"))
        if fc is not None:
            t = fc.get(q("fldCharType"))
            if t == "begin":
                f = Field("complex", para=nearest_p(r), begin_run=r)
                f._sep = False
                f.code_runs.append(r)
                stack.append(f)
                fields.append(f)
                code_of[r] = f
            elif t == "separate" and stack:
                stack[-1]._sep = True
                stack[-1].code_runs.append(r)
                code_of[r] = stack[-1]
            elif t == "end" and stack:
                f = stack.pop()
                f.code_runs.append(r)
                code_of[r] = f
            continue
        it = r.find(q("instrText"))
        if it is None:
            it = r.find(q("delInstrText"))
        if stack and not stack[-1]._sep and it is not None:
            stack[-1].instr += it.text or ""
            stack[-1].code_runs.append(r)
            code_of[r] = stack[-1]
            continue
        if stack:
            if stack[-1]._sep:
                stack[-1].result_runs.append(r)
                result_of[r] = stack[-1]
            else:
                stack[-1].code_runs.append(r)
                code_of[r] = stack[-1]
    return fields, result_of, code_of


# ------------------------------------------------------------------------------------------------ roles

DOC_LABEL_RE = re.compile(r"^(?:electronic\s+)?(?:supplementary|supporting)\s+(?:information|materials?|data|text|"
                          r"notes|methods|appendix)(?:\s+for)?\s*:?$|^extended\s+data$", re.I)
NOTE_RE = re.compile(r"^\s*(?:Supplementary\s+|Extended\s+Data\s+)?Note\s+[A-Z]?\d+\s*(?:\||:|\.|–|—|$)")
REF_HEAD_RE = re.compile(r"^\s*(?:supplementary\s+|methods\s+|online\s+)?(?:references?|bibliography|literature\s+"
                         r"cited|works\s+cited)(?:\s+and\s+notes)?\s*:?\s*$", re.I)
SECTION_WORDS = {"abstract", "summary", "introduction", "main", "main text", "results", "discussion",
                 "results and discussion", "methods", "materials and methods", "experimental section", "conclusion",
                 "conclusions", "acknowledgements", "acknowledgments", "author contributions", "competing interests",
                 "data availability", "code availability", "additional information", "figure legends",
                 "extended data", "contents", "table of contents", "supplementary figures", "supplementary tables",
                 "supplementary notes", "supplementary methods", "supplementary discussion", "online content"}
CAPTION_RE = re.compile(r"^\s*(?P<series>Supplementary\s+|Suppl\.\s+|Extended\s+Data\s+)?(?P<kind>Fig(?:ure)?\.?|"
                        r"Tab(?:le)?\.?)\s*(?P<num>[A-Z]?\d+[a-z]?)(?P<sep>\s*(?:\||:|\.(?!\d)|–|—))?")
AFFIL_HINT = re.compile(r"universit|institut|department|dept\.|laborator|college|school|cent(?:er|re)|academy|"
                        r"hospital|faculty|inc\.|ltd|gmbh|corporation|correspond|e-?mail|@|orcid|these authors|"
                        r"equal(?:ly)? contribut|present address|current address|^\s*[\d*†‡§¶#]", re.I)


@dataclass
class PInfo:
    p: object
    idx: int
    role: str = "body"
    sub: str = ""
    text: str = ""
    in_table: bool = False
    has_pic: bool = False
    inline_math: bool = False
    display_math: bool = False
    tall_math: list = field(default_factory=list)
    old_style: str = ""
    old_style_name: str = ""
    all_bold: bool = False
    cap: dict = field(default_factory=dict)
    flags: list = field(default_factory=list)
    split: dict = field(default_factory=dict)   # bold lead + line break: details for the split


def visible_runs_bold(sheet, p):
    """True if every own, not deleted, non-field-code run with visible text is effectively bold."""
    base = sheet.base_run(p)
    seen = False
    for r in own_runs(p, include_deleted=False):
        txt = "".join(t.text or "" for t in r.findall(q("t")))
        if not txt.strip():
            continue
        if r.find(q("instrText")) is not None:
            continue
        if not sheet.eff_run(base, r).get("b"):
            return False
        seen = True
    return seen


def lead_break(sheet, p, max_chars):
    """Bold lead + manual line break + rest. Returns dict(head_children, br_run, br_index, head_text) or
    dict(reason=...) when the pattern is there but cannot be split safely, or None."""
    kids = [c for c in p if c.tag != q("pPr")]
    base = sheet.base_run(p)
    head_text, depth = "", 0
    for k, c in enumerate(kids):
        n = ln(c)
        if n in ("bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr", "permStart",
                 "permEnd"):
            continue
        if n != "r":
            return {"reason": f"<w:{n}> before the line break"} if head_text.strip() else None
        sub = [x for x in c if x.tag != q("rPr")]
        for j, x in enumerate(sub):
            xn = ln(x)
            if xn == "fldChar":
                t = x.get(q("fldCharType"))
                depth += 1 if t == "begin" else (-1 if t == "end" else 0)
            elif xn == "br" and x.get(q("type")) in (None, "textWrapping"):
                if not head_text.strip():
                    return None
                if depth:
                    return {"reason": "line break inside a field"}
                rest = "".join(t.text or "" for k2 in kids[k:] for t in k2.iter(q("t"), mq("t")))
                if len(head_text.strip()) > max_chars:
                    return {"reason": f"bold lead longer than {max_chars} characters"}
                return {"head_kids": kids[:k], "br_run": c, "br_pos": j, "head_text": head_text,
                        "rest_text": rest}
            elif xn == "t":
                if (x.text or "").strip() and not sheet.eff_run(base, c).get("b"):
                    return None
                head_text += x.text or ""
            elif xn in ("lastRenderedPageBreak", "instrText", "noProof"):
                continue
            elif xn in ("tab", "drawing", "pict", "object", "sym", "footnoteReference", "endnoteReference",
                        "commentReference"):
                if xn == "commentReference":
                    continue
                return None
    return None


def classify(doc_root, sheet, doc_type="auto", subheading_max=160, front_max_chars=400):
    """Paragraph roles of the main story. Returns (list of PInfo, resolved doc_type)."""
    paras = body_paragraphs(doc_root)
    fields, result_of, _ = scan_fields(doc_root.find(q("body")))
    toc_paras = set()
    for f in fields:
        if f.ftype == "PAGEREF" and re.search(r"_Toc", f.instr):
            toc_paras.add(f.para)
    infos = []
    for i, p in enumerate(paras):
        it = PInfo(p=p, idx=i)
        it.text = para_text(p, "accept")
        it.in_table = next(p.iterancestors(q("tbl")), None) is not None
        it.has_pic = has_picture(p)
        inl, disp = math_of(p)
        it.inline_math, it.display_math = bool(inl), bool(disp)
        it.tall_math = sorted({ln(e) for m in inl for e in m.iter() if isinstance(e.tag, str) and e.tag.startswith(
            f"{{{M}}}") and ln(e) in TALL_MATH})
        it.old_style = sheet.para_style(p) or ""
        it.old_style_name = sheet.name(it.old_style)
        it.all_bold = visible_runs_bold(sheet, p) and not it.inline_math
        infos.append(it)

    def sname(it):
        return it.old_style_name.lower()

    def outline(it):
        eff, _ = sheet.eff_para(it.p)
        return eff.get("outlineLvl")

    def in_toc_sdt(p):
        for a in p.iterancestors(q("sdt")):
            g = a.find(f"{q('sdtPr')}/{q('docPartObj')}/{q('docPartGallery')}")
            if g is not None and "table of contents" in (wval(g) or "").lower():
                return True
        return False

    def is_empty(it):
        return not it.text.strip() and not it.has_pic and not it.inline_math and not it.display_math

    # ---- TOC
    for it in infos:
        n = sname(it)
        if re.fullmatch(r"toc \d", n) or it.p in toc_paras:
            it.role = "toc"
        elif n == "toc heading" or (in_toc_sdt(it.p) and it.text.strip()):
            it.role = "toc_heading"

    def heading_kind(it):
        s = it.text.strip()
        n = sname(it)
        lvl = outline(it)
        if it.in_table or it.role in ("toc", "toc_heading"):
            return None
        styled = n == "heading 1" or (lvl == "0" and n != "toc heading")
        if REF_HEAD_RE.match(s) and len(s) < 60 and (styled or it.all_bold or n.startswith("heading")):
            return "references"
        if NOTE_RE.match(s) and (styled or it.all_bold):
            return "note"
        if styled and s:
            return "other"
        if it.all_bold and s.lower().rstrip(":") in SECTION_WORDS:
            return "other"
        return None

    # ---- front matter: title, document label, authors, affiliations
    stage = "title"
    for it in infos:
        if it.role in ("toc", "toc_heading") or it.in_table or heading_kind(it) or it.has_pic:
            break
        s = it.text.strip()
        if CAPTION_RE.match(s) and (CAPTION_RE.match(s).group("sep") or "").strip() == "|":
            break
        if is_empty(it):
            it.role = "empty"
            continue
        if DOC_LABEL_RE.match(s):
            it.role = "doc_label"
            continue
        if len(s) > front_max_chars:
            break
        if stage == "title":
            eff = sheet.eff_run(sheet.base_run(it.p), next(own_runs(it.p, False), etree.Element(q("r"))))
            big = (eff.get("sz") or 0) >= 13
            if sname(it) == "title" or it.all_bold or big:
                it.role, stage = "title", "authors"
                continue
            break
        if stage == "authors":
            sup = any((rpr_layer(r.find(q("rPr"))).get("vertAlign") == "superscript") for r in own_runs(it.p, False))
            if sup or s.count(",") >= 1 or " and " in s or "&" in s:
                it.role, stage = "authors", "affil"
                continue
            break
        if stage == "affil":
            if AFFIL_HINT.search(s):
                it.role = "affiliation"
                continue
            break

    # ---- the rest
    refs_open = False
    for it in infos:
        if it.role in ("toc", "toc_heading", "title", "doc_label", "authors", "affiliation") or (
                it.role == "empty" and it.idx < 50 and not refs_open and it.text == "" and it.role == "empty"):
            if it.role != "empty":
                continue
        s = it.text.strip()
        n = sname(it)
        if it.in_table:
            it.role = "table"
            continue
        hk = heading_kind(it)
        if hk:
            it.role, it.sub = "heading1", hk
            refs_open = hk == "references"
            if n != "heading 1":
                it.flags.append(f"heading 1 assigned (was style '{it.old_style_name}')")
            continue
        m = CAPTION_RE.match(s)
        if m and ((m.group("sep") or "").strip() == "|" or n == "caption"):
            it.role = "caption"
            refs_open = False
            continue
        if re.fullmatch(r"heading [2-9]", n) or (outline(it) or "9") in "12345678" and len(outline(it) or "") == 1:
            it.role, it.sub = "subheading", "style"
            refs_open = False
            continue
        if is_empty(it):
            it.role = "empty"
            continue
        if it.has_pic and not s:
            it.role = "figure"
            continue
        if (it.display_math or it.inline_math) and not s:
            it.role, it.sub = "equation", ("display" if it.display_math else "inline-only")
            continue
        if n == "caption":
            it.role = "caption"
            it.flags.append("caption style without a recognisable label")
            continue
        if it.all_bold and len(s) <= subheading_max:
            it.role = "subheading"
            eff, _ = sheet.eff_para(it.p)
            it.sub = "list" if eff.get("numPr") else "bold"
            refs_open = False
            continue
        if it.all_bold and not refs_open:
            it.flags.append(f"all-bold paragraph longer than {subheading_max} characters: formatted as body")
        lb = lead_break(sheet, it.p, subheading_max) if not it.in_table else None
        if lb and "reason" not in lb:
            it.role, it.sub, it.split = "body", "split", lb
            continue
        if lb:
            it.flags.append(f"bold lead + line break not split: {lb['reason']}")
        if refs_open or n in ("bibliography", "endnote bibliography"):
            it.role = "reference"
            continue
        eff, _ = sheet.eff_para(it.p)
        it.role = "list" if eff.get("numPr") else "body"
        if it.has_pic:
            it.flags.append("picture and text in one paragraph: formatted as text")

    # ---- captions written with ':' or '.' next to a figure or a table
    blocks = [c for c in doc_root.find(q("body")) if ln(c) in ("p", "tbl", "sdt")]
    by_p = {it.p: it for it in infos}
    for k, b in enumerate(blocks):
        it = by_p.get(b)
        if it is None or it.role not in ("body", "list"):
            continue
        m = CAPTION_RE.match(it.text.strip())
        if not m or not (m.group("sep") or "").strip():
            continue
        prev = next((x for x in reversed(blocks[:k]) if not (by_p.get(x) and by_p[x].role == "empty")), None)
        nxt = next((x for x in blocks[k + 1:] if not (by_p.get(x) and by_p[x].role == "empty")), None)
        kind = "table" if m.group("kind").lower().startswith("tab") else "figure"
        if (kind == "figure" and prev is not None and by_p.get(prev) and by_p[prev].role == "figure") or (
                kind == "table" and nxt is not None and ln(nxt) == "tbl"):
            it.role = "caption"
        elif it.text.strip()[:1]:
            it.flags.append("starts like a caption but is not next to a figure/table: formatted as text")

    # ---- caption details
    for it in infos:
        if it.role != "caption":
            continue
        m = CAPTION_RE.match(it.text)
        if not m:
            it.cap = {"kind": "figure", "series": "main", "num": "", "label": "", "sep": ""}
            continue
        ser = (m.group("series") or "").lower()
        it.cap = {"kind": "table" if m.group("kind").lower().startswith("tab") else "figure",
                  "series": "supplementary" if ser.startswith("supp") else "extended" if ser.startswith("ext")
                  else "main", "num": m.group("num"), "label": it.text[:m.end()], "sep": (m.group("sep") or "")}
        it.sub = it.cap["kind"]

    # ---- document type
    if doc_type == "auto":
        caps = [it.cap.get("series") for it in infos if it.role == "caption"]
        si = any(it.role == "doc_label" and re.search(r"supplementary|supporting", it.text, re.I) for it in infos) or \
            any(it.sub == "note" for it in infos) or (caps and caps.count("supplementary") > len(caps) / 2)
        main = caps and (caps.count("main") + caps.count("extended")) > len(caps) / 2
        doc_type = "si" if si else ("main" if main else "other")
    return infos, doc_type


# ------------------------------------------------------------------------------------------------ fonts

def find_font_file(family, extra_dirs=()):
    """Installed font file (path, face index) whose family name (name ID 1 or 16) is `family`, regular face first."""
    from fontTools.ttLib import TTCollection, TTFont
    from prep_word_svgs import font_files  # scripts/ (HKLM + HKCU font registry)
    best = None
    for path in font_files(list(extra_dirs)):
        try:
            fonts = TTCollection(path, lazy=True).fonts if path.suffix.lower() == ".ttc" else [TTFont(path, lazy=True)]
        except Exception:  # noqa: BLE001
            continue
        for k, f in enumerate(fonts):
            try:
                n = f["name"]
                fams = {(n.getDebugName(1) or "").lower(), (n.getDebugName(16) or "").lower()}
                sub = (n.getDebugName(2) or "").lower()
                score = (sub != "regular", "glyf" not in f)
            except Exception:  # noqa: BLE001
                continue
            finally:
                f.close()
            if family.lower() in fams:
                if best is None or score < best[0]:
                    best = (score, path, k)
    return (best[1], best[2]) if best else (None, None)


def font_cmap(path, index=0):
    from fontTools.ttLib import TTFont
    with TTFont(path, fontNumber=index) as f:
        return {cp for cp, glyph in (f.getBestCmap() or {}).items() if glyph != '.notdef' and f.getGlyphID(glyph) != 0}


def clone(e):
    return copy.deepcopy(e)
