"""Low-level .pptx package helpers shared by the vectorize scripts (no PowerPoint needed).

  Package(path)            read a .pptx into memory (parts, relationships, content types); save(path) writes it with
                           the original part order, [Content_Types].xml first
  new_deck(cx, cy, n)      minimal valid deck (one master, one blank layout, theme, n empty slides) of cx x cy EMU;
                           docProps/core.xml with empty title / creator (set them with set_core)
  add_picture(...)         put a PNG / EMF / WMF / SVG picture on a slide (SVG with its PNG fallback, the way
                           PowerPoint stores it: a:blip -> PNG, asvg:svgBlip -> SVG)
  cleanup(pkg)             drop relationships nobody references any more, then media / embeddings / VML drawings that
                           are no longer reachable from the package root; content-type overrides follow
  strip_nogrp(pkg)         remove noGrp="1" from every *Locks element on the slides (all objects stay groupable)
  media_kind(data)         'emf' | 'wmf' | 'svg' | 'png' | 'jpeg' | 'gif' | 'tiff' | 'bmp' | None, from the bytes

Import from a sibling script:  from pptx_package import Package, NS, slide_parts
"""
import datetime as _dt
import posixpath
import re
import zipfile

from lxml import etree

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
}
RID = "{%s}id" % NS["r"]
REMBED = "{%s}embed" % NS["r"]
R_ATTRS = ("{%s}embed" % NS["r"], "{%s}id" % NS["r"], "{%s}link" % NS["r"], "{%s}pict" % NS["r"])
RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
IMG_REL = RT + "image"
NSDECL = 'xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"' % (NS["a"], NS["r"], NS["p"])
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
CTYPES = {"png": "image/png", "jpeg": "image/jpeg", "jpg": "image/jpeg", "gif": "image/gif", "tiff": "image/tiff",
          "tif": "image/tiff", "bmp": "image/bmp", "emf": "image/x-emf", "wmf": "image/x-wmf", "svg": "image/svg+xml",
          "rels": "application/vnd.openxmlformats-package.relationships+xml", "xml": "application/xml"}
EMU_PER_CM = 360000
EMU_PER_PT = 12700


def q(t):
    pre, n = t.split(":")
    return "{%s}%s" % (NS[pre], n)


def tostring(el):
    return etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)


def media_kind(data):
    if len(data) >= 44 and data[:4] == b"\x01\x00\x00\x00" and data[40:44] == b" EMF":
        return "emf"
    if data[:4] == b"\xd7\xcd\xc6\x9a" or (len(data) >= 18 and data[:2] in (b"\x01\x00", b"\x02\x00") and data[2:4] == b"\x09\x00"):
        return "wmf"
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if data[:3] == b"\xff\xd8\xff":
        return "jpeg"
    if data[:4] in (b"GIF8",):
        return "gif"
    if data[:4] in (b"II*\x00", b"MM\x00*"):
        return "tiff"
    if data[:2] == b"BM":
        return "bmp"
    head = data[:2048].lstrip()
    if head.startswith(b"\xef\xbb\xbf"):
        head = head[3:].lstrip()
    if head.startswith(b"<") and b"<svg" in data[:4096]:
        return "svg"
    return None


class Package:
    def __init__(self, path=None):
        self.parts, self.order = {}, []
        if path is not None:
            with zipfile.ZipFile(path) as z:
                for i in z.infolist():
                    self.parts[i.filename] = z.read(i.filename)
                    self.order.append(i.filename)

    # ---------------------------------------------------------------- relationships
    @staticmethod
    def rels_name(part):
        d, f = posixpath.split(part)
        return posixpath.join(d, "_rels", f + ".rels")

    def rels(self, part):
        rn = self.rels_name(part)
        if rn not in self.parts:
            return etree.fromstring(('<Relationships xmlns="%s"/>' % NS["rel"]).encode())
        return etree.fromstring(self.parts[rn])

    def put_rels(self, part, relx):
        self.parts[self.rels_name(part)] = tostring(relx)

    @staticmethod
    def target(part, tgt):
        if tgt.startswith("/"):
            return tgt.lstrip("/")
        return posixpath.normpath(posixpath.join(posixpath.dirname(part), tgt))

    def rel_map(self, part):
        """rId -> (type suffix, absolute part name or external target, element)."""
        out = {}
        for r in self.rels(part):
            ext = r.get("TargetMode") == "External"
            out[r.get("Id")] = (r.get("Type").rsplit("/", 1)[-1], r.get("Target") if ext else self.target(part, r.get("Target")), r)
        return out

    @staticmethod
    def add_rel(relx, rtype, target):
        ids = {r.get("Id") for r in relx}
        n = 1
        while "rId%d" % n in ids:
            n += 1
        el = etree.SubElement(relx, "{%s}Relationship" % NS["rel"])
        el.set("Id", "rId%d" % n)
        el.set("Type", rtype if rtype.startswith("http") else RT + rtype)
        el.set("Target", target)
        return "rId%d" % n

    # ---------------------------------------------------------------- content types
    def ct(self):
        return etree.fromstring(self.parts["[Content_Types].xml"])

    def ensure_default(self, ext, ctype=None):
        ct = self.ct()
        ext = ext.lower()
        if not any((o.get("Extension") or "").lower() == ext for o in ct):
            e = etree.SubElement(ct, "{%s}Default" % NS["ct"])
            e.set("Extension", ext)
            e.set("ContentType", ctype or CTYPES[ext])
            self.parts["[Content_Types].xml"] = tostring(ct)

    def content_type(self, part):
        ct = self.ct()
        for o in ct:
            if o.get("PartName") == "/" + part:
                return o.get("ContentType")
        ext = part.rsplit(".", 1)[-1].lower()
        for o in ct:
            if (o.get("Extension") or "").lower() == ext:
                return o.get("ContentType")
        return None

    # ---------------------------------------------------------------- parts
    def new_media(self, data, ext):
        ext = ext.lower()
        k = 1
        while "ppt/media/image%d.%s" % (k, ext) in self.parts:
            k += 1
        name = "ppt/media/image%d.%s" % (k, ext)
        self.parts[name] = data
        self.ensure_default(ext)
        return name

    def slide_parts(self):
        pres = etree.fromstring(self.parts["ppt/presentation.xml"])
        rm = self.rel_map("ppt/presentation.xml")
        lst = pres.find("p:sldIdLst", NS)
        return [rm[s.get(RID)][1] for s in (lst if lst is not None else [])]

    def slide_size(self):
        pres = etree.fromstring(self.parts["ppt/presentation.xml"])
        s = pres.find("p:sldSz", NS)
        return int(s.get("cx")), int(s.get("cy"))

    def save(self, path):
        names = ["[Content_Types].xml"] + [n for n in self.order if n in self.parts and n != "[Content_Types].xml"]
        names += [n for n in self.parts if n not in names]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zo:
            for n in names:
                zo.writestr(n, self.parts[n])


def slide_parts(pkg):
    return pkg.slide_parts()


# ---------------------------------------------------------------- cleanup
def cleanup(pkg, rel_types=("oleObject", "image", "package", "vmlDrawing")):
    """Drop unreferenced slide relationships of rel_types, then unreachable media / embeddings / drawings parts."""
    for part in list(pkg.parts):
        if not re.match(r"ppt/(slides|slideLayouts|slideMasters)/[^/]+\.xml$", part):
            continue
        rn = pkg.rels_name(part)
        if rn not in pkg.parts:
            continue
        xml = pkg.parts[part]
        used = set(re.findall(rb'r:(?:id|embed|link|pict)="(rId\d+)"', xml))
        relx = etree.fromstring(pkg.parts[rn])
        for r in list(relx):
            t = r.get("Type").rsplit("/", 1)[-1]
            if t in rel_types and r.get("Id").encode() not in used:
                relx.remove(r)
        pkg.parts[rn] = tostring(relx)
    # reachability from the package root
    reach, todo = set(), ["_rels/.rels"]
    while todo:
        rn = todo.pop()
        if rn not in pkg.parts:
            continue
        src = rn.replace("_rels/", "")[:-len(".rels")]
        for r in etree.fromstring(pkg.parts[rn]):
            if r.get("TargetMode") == "External":
                continue
            t = pkg.target(src if src else "", r.get("Target")) if src else r.get("Target").lstrip("/")
            if t not in reach:
                reach.add(t)
                todo.append(pkg.rels_name(t))
    removed = []
    for n in list(pkg.parts):
        top = n.split("/")
        if len(top) >= 3 and top[0] == "ppt" and top[1] in ("media", "embeddings", "drawings"):
            if "_rels" in top:
                owner = n.replace("_rels/", "")[:-len(".rels")]
                if owner not in reach:
                    del pkg.parts[n]
                    removed.append(n)
            elif n not in reach:
                del pkg.parts[n]
                removed.append(n)
    ct = pkg.ct()
    for o in list(ct):
        pn = o.get("PartName")
        if pn and pn.lstrip("/") in removed:
            ct.remove(o)
    pkg.parts["[Content_Types].xml"] = tostring(ct)
    return removed


def strip_nogrp(pkg):
    """Unlock drawing objects, including untouched pictures, groups and master/layout objects."""
    n = 0
    for part, data in list(pkg.parts.items()):
        if not part.startswith('ppt/') or not part.endswith('.xml') or b'noGrp' not in data:
            continue
        root = etree.fromstring(data)
        changed = False
        for lock in root.xpath('//*[@noGrp]'):
            if etree.QName(lock).localname.endswith('Locks') and lock.get('noGrp') in ('true', '1'):
                del lock.attrib['noGrp']
                n += 1
                changed = True
        if changed:
            pkg.parts[part] = tostring(root)
    return n


def house_canvas(w, h, width_cm=None, height_cm=None):
    """Top-left placement at actual size; never shrink/centre to fit the page."""
    w, h = round(w), round(h)
    pw = round((18 if width_cm is None else width_cm) * EMU_PER_CM)
    ph = max(914400, h) if height_cm is None else round(height_cm * EMU_PER_CM)
    if min(w, h) <= 0 or min(pw, ph) < 914400 or max(pw, ph) > 51206400:
        raise ValueError('invalid source or page dimensions (PowerPoint pages: 1..56 inches)')
    if w > pw or h > ph:
        raise ValueError('source exceeds page at physical size; refusing to stretch, shrink or crop')
    return pw, ph


# ---------------------------------------------------------------- new deck
_THEME = """<a:theme xmlns:a="%s" name="Blank"><a:themeElements>
<a:clrScheme name="Blank"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>
<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>
<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Blank"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Blank"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>""" % NS["a"]

_EMPTY_TREE = ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>'
               '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree>')
_CLRMAP = ('bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" '
           'accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"')


def _rels(items):
    body = "".join('<Relationship Id="%s" Type="%s" Target="%s"/>' % (i, t if t.startswith("http") else RT + t, g) for i, t, g in items)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">%s</Relationships>' % (NS["rel"], body)).encode()


def _x(s):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + s).encode("utf-8")


def new_deck(cx, cy, n_slides=1):
    """Minimal deck of cx x cy EMU (PowerPoint accepts 914400..51206400 per side) with n empty slides."""
    cx, cy = int(min(max(cx, 914400), 51206400)), int(min(max(cy, 914400), 51206400))
    pkg = Package()
    P = pkg.parts
    ov = [("/ppt/presentation.xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"),
          ("/ppt/slideMasters/slideMaster1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"),
          ("/ppt/slideLayouts/slideLayout1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"),
          ("/ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"),
          ("/ppt/presProps.xml", "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"),
          ("/ppt/tableStyles.xml", "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"),
          ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml")]
    ov += [("/ppt/slides/slide%d.xml" % k, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
           for k in range(1, n_slides + 1)]
    P["[Content_Types].xml"] = _x('<Types xmlns="%s"><Default Extension="rels" ContentType="%s"/><Default Extension="xml" '
                                  'ContentType="application/xml"/>%s</Types>' % (
                                      NS["ct"], CTYPES["rels"], "".join('<Override PartName="%s" ContentType="%s"/>' % o for o in ov)))
    P["_rels/.rels"] = _rels([("rId1", RT + "officeDocument", "ppt/presentation.xml"),
                              ("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                               "docProps/core.xml")])
    now = _dt.datetime.now(_dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    P["docProps/core.xml"] = _x(
        '<cp:coreProperties xmlns:cp="%s" xmlns:dc="%s" xmlns:dcterms="%s" xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title></dc:title><dc:creator></dc:creator>'
        '<cp:lastModifiedBy></cp:lastModifiedBy><cp:revision>1</cp:revision>'
        '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified>'
        '</cp:coreProperties>' % (NS["cp"], NS["dc"], NS["dcterms"], now, now))
    sld_ids = "".join('<p:sldId id="%d" r:id="rId%d"/>' % (255 + k, k + 1) for k in range(1, n_slides + 1))
    P["ppt/presentation.xml"] = _x(
        '<p:presentation %s saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        '<p:sldIdLst>%s</p:sldIdLst><p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle/>'
        '</p:presentation>' % (NSDECL, sld_ids, cx, cy))
    k0 = n_slides + 2
    P["ppt/_rels/presentation.xml.rels"] = _rels(
        [("rId1", "slideMaster", "slideMasters/slideMaster1.xml")]
        + [("rId%d" % (k + 1), "slide", "slides/slide%d.xml" % k) for k in range(1, n_slides + 1)]
        + [("rId%d" % k0, "theme", "theme/theme1.xml"), ("rId%d" % (k0 + 1), "presProps", "presProps.xml"),
           ("rId%d" % (k0 + 2), "tableStyles", "tableStyles.xml")])
    P["ppt/presProps.xml"] = _x('<p:presentationPr %s/>' % NSDECL)
    P["ppt/tableStyles.xml"] = _x('<a:tblStyleLst xmlns:a="%s" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>' % NS["a"])
    P["ppt/theme/theme1.xml"] = _x(_THEME)
    P["ppt/slideMasters/slideMaster1.xml"] = _x(
        '<p:sldMaster %s><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>%s</p:cSld>'
        '<p:clrMap %s/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
        '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>' % (NSDECL, _EMPTY_TREE, _CLRMAP))
    P["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = _rels([("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                                                              ("rId2", "theme", "../theme/theme1.xml")])
    P["ppt/slideLayouts/slideLayout1.xml"] = _x(
        '<p:sldLayout %s preserve="1" type="blank"><p:cSld name="Blank">%s</p:cSld><p:clrMapOvr><a:masterClrMapping/>'
        '</p:clrMapOvr></p:sldLayout>' % (NSDECL, _EMPTY_TREE))
    P["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = _rels([("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")])
    for k in range(1, n_slides + 1):
        P["ppt/slides/slide%d.xml" % k] = _x('<p:sld %s><p:cSld>%s</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
                                             % (NSDECL, _EMPTY_TREE))
        P["ppt/slides/_rels/slide%d.xml.rels" % k] = _rels([("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")])
    pkg.order = list(P)
    return pkg


def set_core(pkg, title=None, creator=None):
    core = pkg.parts.get("docProps/core.xml")
    if core is None:
        return
    x = etree.fromstring(core)
    for tag, val in (("dc:title", title), ("dc:creator", creator)):
        if val is None:
            continue
        e = x.find(tag, NS)
        if e is not None:
            e.text = val
    pkg.parts["docProps/core.xml"] = tostring(x)


# ---------------------------------------------------------------- pictures
def max_shape_id(slide_xml):
    ids = [int(v) for v in re.findall(rb'<p:cNvPr[^>]*\bid="(\d+)"', slide_xml)]
    return max(ids + [1])


def pic_xml(sid, name, rid, box, svg_rid=None, crop=None, extra_sppr="", flip=""):
    X, Y, W, H = (int(round(v)) for v in box)
    ext = ""
    if svg_rid:
        ext = ('<a:extLst><a:ext uri="%s"><asvg:svgBlip xmlns:asvg="%s" r:embed="%s"/></a:ext></a:extLst>'
               % (SVG_EXT_URI, NS["asvg"], svg_rid))
    src = ""
    if crop and any(abs(v) > 1e-9 for v in crop):
        src = '<a:srcRect l="%d" t="%d" r="%d" b="%d"/>' % tuple(int(round(v * 100000)) for v in crop)
    return ('<p:pic %s><p:nvPicPr><p:cNvPr id="%d" name="%s"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="%s">%s</a:blip>%s<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            '<p:spPr><a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>%s</p:spPr>'
            '</p:pic>') % (NSDECL, sid, xml_attr(name), rid, ext, src, flip, X, Y, W, H, extra_sppr)


def add_picture_media(pkg, slide_part, data, fallback_png=None):
    """Store picture bytes as media of a slide -> (rId of the a:blip, rId of the svgBlip or None).

    data: PNG/JPEG/EMF/WMF bytes, or SVG bytes (then fallback_png, the PNG PowerPoint shows without SVG support)."""
    kind = media_kind(data)
    if kind is None:
        raise ValueError("unknown picture format")
    relx = pkg.rels(slide_part)
    svg_rid = None
    if kind == "svg":
        if fallback_png is None:
            raise ValueError("SVG picture needs a PNG fallback")
        mp = pkg.new_media(data, "svg")
        svg_rid = Package.add_rel(relx, "image", "../media/" + posixpath.basename(mp))
        data, kind = fallback_png, "png"
    mp = pkg.new_media(data, kind)
    rid = Package.add_rel(relx, "image", "../media/" + posixpath.basename(mp))
    pkg.put_rels(slide_part, relx)
    return rid, svg_rid


def append_to_slide(pkg, slide_part, xml_fragments):
    """Append shape XML strings (each declaring the a/r/p namespaces, see NSDECL) to the slide's spTree."""
    sx = etree.fromstring(pkg.parts[slide_part])
    tree = sx.find("p:cSld/p:spTree", NS)
    for frag in xml_fragments:
        tree.append(etree.fromstring(frag.encode("utf-8") if isinstance(frag, str) else frag))
    pkg.parts[slide_part] = tostring(sx)


def add_picture(pkg, slide_part, data, box, name, fallback_png=None, crop=None, extra_sppr=""):
    """Put one picture on a slide at box (x, y, cx, cy) EMU (SVG needs fallback_png)."""
    rid, svg_rid = add_picture_media(pkg, slide_part, data, fallback_png)
    sid = max_shape_id(pkg.parts[slide_part]) + 1
    append_to_slide(pkg, slide_part, [pic_xml(sid, name, rid, box, svg_rid, crop, extra_sppr)])
    return sid


def xml_attr(s):
    return (s or "").replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;").replace(">", "&gt;")
