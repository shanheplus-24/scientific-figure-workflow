"""Convert SVG primitive dictionaries into native DrawingML shapes.

User coordinates map through frame_px to the requested slide box in EMU.
"""
from native_picture import NativePictures
import math
from xml.sax.saxutils import escape

from shapely.geometry import LineString, Polygon, MultiPolygon, GeometryCollection, MultiLineString, box
from shapely.ops import unary_union

from svg_geometry import flatten

def hexcol(c):
    return "%02X%02X%02X" % tuple(int(max(0, min(255, round(v)))) for v in c)


class Style:
    """Identity style; subclass to unify fonts / sizes / colors / widths."""

    def font(self, face, bold, italic):
        return face

    def text_size(self, pt, line):
        return pt

    def color(self, rgb, role):
        return rgb

    def line_width(self, w_pt, stroke, role):
        return w_pt

    def text(self, s, line):
        return s


class Builder(NativePictures):
    def __init__(self, emf, box_emu, crop=(0, 0, 0, 0), style=None, name="Figure", id_start=1000, media_cb=None,
                 drop_page_bg=True, gscale=(1.0, 1.0), min_stroke_pt=0.0, effect_xml=None):
        self.emf = emf
        # SVG sources: PowerPoint renders an SVG stroke at its true width, a native line at >= 1 device pixel,
        # so strokes far below a pixel (invisible in the SVG render) are not emitted
        self.min_stroke_pt = min_stroke_pt
        # picture effect (a:effectLst, e.g. glow) carried over onto one silhouette shape behind the group
        self.effect_xml = effect_xml
        self.gs = math.sqrt(abs(gscale[0] * gscale[1])) or 1.0
        self.box_emu = box_emu
        X, Y, W, H = box_emu
        l, t, r, b = crop
        fx0, fy0, fx1, fy1 = emf.frame_px
        fw, fh = (fx1 - fx0), (fy1 - fy0)
        self.sx = W / (fw * (1 - l - r))
        self.sy = H / (fh * (1 - t - b))
        self.ox = X - (fx0 + l * fw) * self.sx
        self.oy = Y - (fy0 + t * fh) * self.sy
        self.s = math.sqrt(abs(self.sx * self.sy))
        self.cropclip = None
        if any(v > 1e-6 for v in crop):
            self.cropclip = box(fx0 + l * fw, fy0 + t * fh, fx1 - r * fw, fy1 - b * fh)
        self.frame_area = fw * fh
        self.style = style or Style()
        self.name = name
        self.nid = id_start
        self.media_cb = media_cb  # callable(png_bytes) -> rId
        self.drop_page_bg = drop_page_bg
        self.items = []
        self.stats = {"lines": 0, "fills": 0, "texts": 0, "pics": 0, "dropped_bg": 0}

    # ---------------------------------------------------------------- coords
    def E(self, x, y):
        return (self.ox + x * self.sx, self.oy + y * self.sy)

    def next_id(self):
        self.nid += 1
        return self.nid

    # ---------------------------------------------------------------- geometry & clipping
    @staticmethod
    def subs_bbox(subs):
        xs, ys = [], []
        for cmds, cl in subs:
            for c in cmds:
                xs.extend(c[1::2]); ys.extend(c[2::2])
        return (min(xs), min(ys), max(xs), max(ys)) if xs else (0, 0, 0, 0)

    def clip_of(self, p):
        c = p.get("clip")
        if self.cropclip is not None:
            c = self.cropclip if c is None else c.intersection(self.cropclip)
        return c

    def clip_strokes(self, subs, clip):
        if clip is None:
            return subs
        bb = self.subs_bbox(subs)
        if box(*bb).within(clip.buffer(0.01)):
            return subs
        out = []
        for cmds, cl in subs:
            pts = flatten(cmds, steps=16)
            if cl and pts:
                pts = pts + [pts[0]]
            if len(pts) < 2:
                continue
            ls = LineString(pts)
            if ls.length == 0:
                continue
            g = ls.intersection(clip)
            for part in iter_lines(g):
                cs = list(part.coords)
                if len(cs) >= 2:
                    out.append(([("M",) + cs[0]] + [("L",) + c for c in cs[1:]], False))
        return out

    def clip_fills(self, subs, rule, clip):
        if clip is None:
            return [(c, True) for c, cl in subs]
        bb = self.subs_bbox(subs)
        if box(*bb).within(clip.buffer(0.01)):
            return [(c, True) for c, cl in subs]
        g = fill_geometry(subs, rule)
        if g is None or g.is_empty:
            return []
        g = g.intersection(clip)
        out = []
        for poly in iter_polys(g):
            for ring in [poly.exterior] + list(poly.interiors):
                cs = list(ring.coords)[:-1]
                if len(cs) >= 3:
                    out.append(([("M",) + cs[0]] + [("L",) + c for c in cs[1:]], True))
        return out

    # ---------------------------------------------------------------- collect
    def collect(self):
        prims = self.emf.prims
        self.stats["gradients"] = sum(1 for p in prims if p.get("fill") and p["fill"].get("grad_abs"))
        for p in prims:
            if p["t"] == "path":
                self.add_path(p)
            elif p["t"] == "text":
                if self.clip_of(p) is not None:
                    raise ValueError("unsupported SVG text: cropped/clipped native label")
                # The SVG text node already defines one independent rich-text label.
                self.items.append(p["line"])
            elif p["t"] == "image":
                self.add_image(p)

    def add_path(self, p):
        subs = [(c, cl) for c, cl in p["subs"] if len(c) >= 2]
        if not subs:
            return
        clip = self.clip_of(p)
        if clip is not None and clip.is_empty:
            return
        fill, stroke = p["fill"], p["stroke"]
        if stroke is not None and self.min_stroke_pt and stroke["width"] * self.s * self.gs / 12700.0 < self.min_stroke_pt:
            stroke = None
            self.stats["thin_strokes_dropped"] = self.stats.get("thin_strokes_dropped", 0) + 1
            if fill is None:
                return
        if stroke and not math.isclose(self.sx, self.sy, rel_tol=1e-8):
            raise ValueError('anisotropic target stroke is not representable as a native line')
        if fill is not None and fill.get("alpha", 1) == 0:
            fill = None
        if fill is not None and stroke is None and self.drop_page_bg and not p.get("band"):
            bb = self.subs_bbox(subs)
            area = (bb[2] - bb[0]) * (bb[3] - bb[1])
            if tuple(fill["color"]) == (255, 255, 255) and area >= 0.85 * self.frame_area and len(subs) == 1:
                self.stats["dropped_bg"] += 1
                return
        if fill is not None and p.get("band"):
            fill = dict(fill, band=True)  # gradient band pieces: no series mapping, only colour transfer
        ellipse = p.get('ellipse_bbox') if clip is None else None
        if ellipse is not None and stroke and stroke.get('dash'):
            raise ValueError('dash origin on native ellipse unsupported')
        meta = {'ellipse_bbox': ellipse, 'outlined_clip': p.get('outlined_clip', False)}
        if fill is not None:
            fs = self.clip_fills(subs, p["rule"], clip)
            if fs and fill.get("grad_abs"):
                bb = ellipse or self.subs_bbox(fs)
                fill = dict(fill, grad=relative_stops(fill["grad_abs"], fill["grad_axis"], bb),
                            ang=0 if fill["grad_axis"] == "x" else 5400000)
            if fs:
                same = clip is None or fs == [(c, True) for c, cl in subs]
                if stroke is not None and same:
                    self.items.append(dict(k='shape', subs=subs, fill=fill, stroke=stroke, **meta))
                    return
                self.items.append(dict(k='shape', subs=fs, fill=fill, stroke=None, **meta))
        if stroke is not None:
            ss = self.clip_strokes(subs, clip)
            if ss:
                self.items.append(dict(k='shape', subs=ss, fill=None, stroke=stroke, **meta))

    # ---------------------------------------------------------------- XML
    def xml_shape(self, it):
        subs = it["subs"]
        pts_e = []
        for cmds, cl in subs:
            ec = []
            for c in cmds:
                if c[0] in ("M", "L"):
                    ec.append((c[0],) + self.E(c[1], c[2]))
                else:
                    ec.append(("C",) + self.E(c[1], c[2]) + self.E(c[3], c[4]) + self.E(c[5], c[6]))
            pts_e.append((ec, cl))
        xs = [v for ec, cl in pts_e for c in ec for v in c[1::2]]
        ys = [v for ec, cl in pts_e for c in ec for v in c[2::2]]
        if not xs:
            return ""
        x0, y0, x1, y1 = min(xs), min(ys), max(xs), max(ys)
        X0, Y0 = int(math.floor(x0)), int(math.floor(y0))
        W = max(1, int(math.ceil(x1)) - X0)
        H = max(1, int(math.ceil(y1)) - Y0)
        P = []
        for ec, cl in pts_e:
            for c in ec:
                if c[0] == "M":
                    P.append('<a:moveTo><a:pt x="%d" y="%d"/></a:moveTo>' % (round(c[1] - X0), round(c[2] - Y0)))
                elif c[0] == "L":
                    P.append('<a:lnTo><a:pt x="%d" y="%d"/></a:lnTo>' % (round(c[1] - X0), round(c[2] - Y0)))
                else:
                    P.append('<a:cubicBezTo><a:pt x="%d" y="%d"/><a:pt x="%d" y="%d"/><a:pt x="%d" y="%d"/></a:cubicBezTo>' % (
                        round(c[1] - X0), round(c[2] - Y0), round(c[3] - X0), round(c[4] - Y0), round(c[5] - X0), round(c[6] - Y0)))
            if cl:
                P.append("<a:close/>")
        fill, stroke = it["fill"], it["stroke"]
        pattr = ""
        if fill is None:
            pattr = ' fill="none"'
        if stroke is None:
            pattr += ' stroke="0"'
        fx = self.fill_xml(fill)
        lx = self.line_xml(stroke)
        sid = self.next_id()
        label = 'Freeform'
        if it.get('outlined_clip'):
            label = 'Outlined clipped stroke'
            self.stats['outlined_clipped_strokes'] = self.stats.get('outlined_clipped_strokes', 0) + 1
        elif fill is None:
            self.stats["lines"] += 1
        else:
            self.stats["fills"] += 1
        geom = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
                '<a:pathLst><a:path w="%d" h="%d"%s>%s</a:path></a:pathLst></a:custGeom>' % (W, H, pattr, ''.join(P)))
        if it.get('ellipse_bbox') is not None:
            x0, y0, x1, y1 = it['ellipse_bbox']
            X0, Y0 = map(round, self.E(x0, y0))
            X1, Y1 = map(round, self.E(x1, y1))
            W, H = X1-X0, Y1-Y0
            if min(W, H) <= 0:
                raise ValueError('ellipse below DrawingML resolution')
            geom = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
            label = 'Ellipse'
        return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                '%s%s%s</p:spPr></p:sp>' % (sid, label, sid, X0, Y0, W, H, geom, fx, lx))

    def color_xml(self, rgb, alpha, role):
        rgb = self.style.color(tuple(rgb), role)
        if hasattr(self.style, "alpha"):
            alpha = self.style.alpha(alpha, role)
        a = ""
        if alpha is not None and alpha != 1:
            a = '<a:alpha val="%d"/>' % int(round(alpha * 100000))
        return '<a:srgbClr val="%s">%s</a:srgbClr>' % (hexcol(rgb), a) if a else '<a:srgbClr val="%s"/>' % hexcol(rgb)

    def fill_xml(self, fill):
        if fill is None:
            return "<a:noFill/>"
        if fill.get("hatch") is not None and "hatch" in fill:
            prst = {0: "horz", 1: "vert", 2: "dnDiag", 3: "upDiag", 4: "cross", 5: "diagCross"}.get(fill["hatch"], "pct50")
            bg = '<a:srgbClr val="%s"/>' % hexcol(fill["bk"]) if fill.get("bk") else '<a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr>'
            return '<a:pattFill prst="%s"><a:fgClr>%s</a:fgClr><a:bgClr>%s</a:bgClr></a:pattFill>' % (
                prst, self.color_xml(fill["color"], 1.0, "fill"), bg)
        if fill.get("grad"):
            gs = "".join('<a:gs pos="%d">%s</a:gs>' % (int(round(pos * 100000)), self.color_xml(c, a, "band")) for pos, c, a in fill["grad"])
            return '<a:gradFill rotWithShape="1"><a:gsLst>%s</a:gsLst><a:lin ang="%d" scaled="0"/></a:gradFill>' % (gs, fill.get("ang", 5400000))
        return "<a:solidFill>%s</a:solidFill>" % self.color_xml(fill["color"], fill.get("alpha", 1.0), "band" if fill.get("band") else "fill")

    def line_xml(self, stroke):
        if stroke is None:
            return "<a:ln><a:noFill/></a:ln>"
        wpt = stroke["width"] * self.s * self.gs / 12700.0
        wpt = self.style.line_width(wpt, stroke, "line")
        w = max(1, int(round(wpt * 12700)))
        cap = stroke.get("cap", "flat")
        dash = ""
        d = stroke.get("dash")
        if isinstance(d, str):
            dash = '<a:prstDash val="%s"/>' % {"dash": "dash", "dot": "sysDot", "dashdot": "dashDot", "dashdotdot": "lgDashDotDot"}[d]
        elif isinstance(d, list) and d:
            wdev = stroke["width"] or 1
            pairs = d if len(d) % 2 == 0 else d * 2
            ds = []
            for k in range(0, len(pairs), 2):
                ds.append('<a:ds d="%d" sp="%d"/>' % (max(1, int(pairs[k] / wdev * 100000)), max(1, int(pairs[k + 1] / wdev * 100000))))
            dash = "<a:custDash>%s</a:custDash>" % "".join(ds)
        join = {"round": "<a:round/>", "bevel": "<a:bevel/>", "miter": '<a:miter lim="800000"/>'}.get(stroke.get("join"), "<a:round/>")
        return '<a:ln w="%d" cap="%s"><a:solidFill>%s</a:solidFill>%s%s</a:ln>' % (
            w, cap, self.color_xml(stroke["color"], stroke.get("alpha", 1.0), "line"), dash, join)

    def xml_text(self, L):
        base = L["base"]
        if not math.isclose(self.sx, self.sy, rel_tol=1e-8) or self.sx <= 0:
            raise ValueError("unsupported SVG text: stretched or reflected target box")
        # Shape rotation pivots at its centre, not at the SVG baseline.
        ux, uy = base["ux"] * self.sx, base["uy"] * self.sy
        n = math.hypot(ux, uy) or 1.0
        ux, uy = ux / n, uy / n
        vx, vy = -uy, ux
        scale_u = math.hypot(base["ux"] * self.sx, base["uy"] * self.sy)
        W = L["W"] * scale_u
        em = base["em"] * self.s
        pt0 = em * self.gs / 12700.0
        pt = self.style.text_size(pt0, L)
        ratio = pt / pt0 if pt0 else 1.0
        W2 = W * ratio
        emu = pt * 12700.0 / self.gs
        bx, by = self.E(L["bx"], L["by"])
        al = L["align"]
        if al == "l":
            ax, ay, cu = bx, by, W2 / 2
        elif al == "r":
            ax, ay, cu = bx + ux * W, by + uy * W, -W2 / 2
        else:
            ax, ay, cu = bx + ux * W / 2, by + uy * W / 2, 0.0
        h = L["line_em"] * emu
        cv = h / 2 - L["baseline_em"] * emu
        cx, cy = ax + ux * cu + vx * cv, ay + uy * cu + vy * cv
        bw = W2  # no padding: it would move start/end anchors
        offx, offy = cx - bw / 2, cy - h / 2
        ang = math.degrees(math.atan2(uy, ux))
        rot = int(round((ang % 360) * 60000)) % 21600000
        rot_attr = ' rot="%d"' % rot if rot else ""
        runs_xml = []
        for r in L["runs"]:
            s = self.style.text(r["_text"], L)
            if not s:
                continue
            face = self.style.font(r["face"], r["bold"], r["italic"])
            col = self.style.color(tuple(r["color"]), "text")
            size = round(pt * 100 * r["size_ratio"])
            if not 100 <= size <= 400000:
                raise ValueError("unsupported SVG text: font size outside DrawingML range (1..4000 pt)")
            attrs = ' lang="en-US" sz="%d" kern="0"' % size
            if r["bold"]:
                attrs += ' b="1"'
            else:
                attrs += ' b="0"'
            if r["italic"]:
                attrs += ' i="1"'
            if r["underline"]:
                attrs += ' u="sng"'
            if r["baseline"]:
                # Keep parent sz: PowerPoint reduces the glyphs for a native
                # superscript/subscript itself, just as when toggled in its UI.
                attrs += ' baseline="%d"' % r["baseline"]
            attrs += ' dirty="0"'
            # a:t is an xsd:string; its whitespace facet already preserves spaces.
            runs_xml.append('<a:r><a:rPr%s><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/><a:ea typeface="%s"/><a:cs typeface="%s"/></a:rPr><a:t>%s</a:t></a:r>' % (
                attrs, hexcol(col), escape(face, {'"': "&quot;"}), escape(face, {'"': "&quot;"}), escape(face, {'"': "&quot;"}), escape(s)))
        if not runs_xml:
            return ""
        algn = {"l": "l", "c": "ctr", "r": "r"}[al]
        sid = self.next_id()
        self.stats["texts"] += 1
        return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="Text %d"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                '<p:spPr><a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
                '<a:p><a:pPr algn="%s"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>%s</a:p></p:txBody></p:sp>') % (
            sid, sid, rot_attr, round(offx), round(offy), max(1, round(bw)), max(1, round(h)), algn, "".join(runs_xml))

    def build(self):
        self.collect()
        if hasattr(self.style, "prepare"):
            self.style.prepare(self)
        parts = []
        for it in self.items:
            if it["k"] == "shape":
                parts.append(self.xml_shape(it))
            elif it["k"] == "text":
                parts.append(self.xml_text(it))
            elif it["k"] == "pic":
                parts.append(self.xml_pic(it))
        parts = [p for p in parts if p]
        if self.effect_xml:
            sil = self.silhouette_xml()
            if sil:
                parts.insert(0, sil)
        return parts

    def silhouette_xml(self):
        """One shape = union outline of all filled / stroked shapes, carrying the picture's effect (glow, shadow).

        It sits behind the group, fully covered by it, so only the effect around the outline shows - the same
        silhouette PowerPoint uses when the effect is applied to the original picture."""
        geoms = []
        fill_col = None
        for it in self.items:
            if it["k"] != "shape":
                continue
            if it["fill"] is not None:
                g = fill_geometry(it["subs"], "winding")
                if g is not None and not g.is_empty:
                    geoms.append(g)
                if fill_col is None and it["fill"].get("color") is not None:
                    fill_col = it["fill"]["color"]
            if it["stroke"] is not None and it["stroke"]["width"] > 0:
                hw = it["stroke"]["width"] / 2.0
                for cmds, cl in it["subs"]:
                    pts = flatten(cmds, steps=16)
                    if cl and pts:
                        pts = pts + [pts[0]]
                    if len(pts) >= 2:
                        geoms.append(LineString(pts).buffer(hw))
        if not geoms:
            return ""
        u = unary_union(geoms)
        subs = []
        for poly in iter_polys(u):
            for ring in [poly.exterior] + list(poly.interiors):
                cs = list(ring.coords)[:-1]
                if len(cs) >= 3:
                    subs.append(([("M",) + cs[0]] + [("L",) + c for c in cs[1:]], True))
        if not subs:
            return ""
        nfills = self.stats["fills"]
        x = self.xml_shape({"subs": subs, "fill": {"color": fill_col or (255, 255, 255), "alpha": 1.0}, "stroke": None})
        self.stats["fills"] = nfills
        self.stats["effect_silhouette"] = 1
        x = x.replace('name="Freeform ', 'name="Effect outline ', 1)
        return x.replace("</p:spPr>", self.effect_xml + "</p:spPr>", 1)


# ---------------------------------------------------------------- utils

def signed_area(pts):
    a = 0.0
    for i in range(len(pts)):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % len(pts)]
        a += x1 * y2 - x2 * y1
    return a / 2.0


def fill_geometry(subs, rule):
    """Shapely geometry of filled subpaths; 'winding' approximated by orientation (opposite = hole)."""
    from shapely.validation import make_valid
    items = []
    for cmds, cl in subs:
        pts = flatten(cmds, steps=16)
        if len(pts) < 3:
            continue
        pg = Polygon(pts)
        if not pg.is_valid:
            pg = make_valid(pg)
            pg = unary_union([q for q in iter_polys(pg)]) if not pg.is_empty else pg
        if pg.is_empty:
            continue
        items.append((pg, signed_area(pts)))
    if not items:
        return None
    if rule == "evenodd":
        g = items[0][0]
        for pg, _ in items[1:]:
            g = g.symmetric_difference(pg)
        return g
    ref = max(items, key=lambda t: abs(t[1]))[1]
    pos = [pg for pg, a in items if a * ref >= 0]
    neg = [pg for pg, a in items if a * ref < 0]
    g = unary_union(pos)
    if neg:
        g = g.difference(unary_union(neg))
    return g


def iter_lines(g):
    if g.is_empty:
        return
    if isinstance(g, LineString):
        yield g
    elif isinstance(g, (MultiLineString, GeometryCollection)):
        for x in g.geoms:
            yield from iter_lines(x)


def iter_polys(g):
    if g.is_empty:
        return
    if isinstance(g, Polygon):
        yield g
    elif isinstance(g, (MultiPolygon, GeometryCollection)):
        for x in g.geoms:
            yield from iter_polys(x)


def relative_stops(stops, axis, bb):
    """Absolute stop coordinates -> positions 0..1 inside the final shape box (stops outside are clipped)."""
    lo, hi = (bb[0], bb[2]) if axis == "x" else (bb[1], bb[3])
    span = (hi - lo) or 1.0

    def at(x):
        if x <= stops[0][0]:
            return stops[0][1], stops[0][2]
        for (pa, ca, aa), (pb, cb, ab) in zip(stops, stops[1:]):
            if pa <= x <= pb:
                t = (x - pa) / ((pb - pa) or 1.0)
                return tuple(int(round(u + t * (v - u))) for u, v in zip(ca, cb)), aa + t * (ab - aa)
        return stops[-1][1], stops[-1][2]

    out = [((pos-lo)/span, c, a) for pos, c, a in stops if lo <= pos <= hi]
    if not out or out[0][0] != 0:
        out.insert(0, (0.0,) + at(lo))
    if out[-1][0] != 1:
        out.append((1.0,) + at(hi))
    return out
