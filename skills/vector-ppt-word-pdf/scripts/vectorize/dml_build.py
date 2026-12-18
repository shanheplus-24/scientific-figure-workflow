"""Turn EMF primitives (emf_parse) into DrawingML shapes (a p:grpSp XML string) placed in a slide box.

Coordinates: device px of the EMF are mapped to slide EMU through the EMF frame and the picture's box/crop.
Shapes: freeform (custGeom) lines/fills, text boxes with native super/subscript runs, PNG pictures for rasters.
"""
import math
from xml.sax.saxutils import escape

from native_picture import NativePictures
from shapely.geometry import LineString, Polygon, MultiPolygon, GeometryCollection, MultiLineString, box
from shapely.ops import unary_union

from emf_parse import flatten

ASC = 0.97   # PowerPoint: baseline below box top, in em (Graphik, measured)
LINE_H = 1.20  # line box height in em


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
        # Colour similarity and adjacency cannot distinguish heatmap cells from a gradient.
        # Only an explicit gradient record supplies grad_abs; keep every other primitive.
        prims = self.emf.prims
        self.stats["gradients"] = sum(1 for p in prims if p.get("fill") and p["fill"].get("grad_abs"))
        for p in prims:
            if p["t"] == "path":
                self.add_path(p)
            elif p["t"] == "text":
                clip = self.clip_of(p)
                if clip is not None:
                    if clip.is_empty:
                        continue
                    tb = text_poly(p)
                    if not tb.intersects(clip):
                        continue
                if not p["text"].strip():
                    continue
                self.items.append({"k": "textrun", "p": p})
            elif p["t"] == "image":
                self.add_image(p)
        self.merge_text_lines()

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
        if fill is not None and fill.get("alpha", 1) <= 0.001:
            fill = None
        if fill is not None and stroke is None and self.drop_page_bg and not p.get("band"):
            bb = self.subs_bbox(subs)
            area = (bb[2] - bb[0]) * (bb[3] - bb[1])
            if tuple(fill["color"]) == (255, 255, 255) and area >= 0.85 * self.frame_area and len(subs) == 1:
                self.stats["dropped_bg"] += 1
                return
        if fill is not None and p.get("band"):
            fill = dict(fill, band=True)  # gradient band pieces: no series mapping, only colour transfer
        if fill is not None:
            fs = self.clip_fills(subs, p["rule"], clip)
            if fs and fill.get("grad_abs"):
                bb = self.subs_bbox(fs)
                fill = dict(fill, band=True, grad=relative_stops(fill["grad_abs"], fill["grad_axis"], bb),
                            ang=0 if fill["grad_axis"] == "x" else 5400000)
                self.items.append({"k": "shape", "subs": fs, "fill": fill, "stroke": None, "band": True})
                return
            if fs:
                same = clip is None or fs == [(c, True) for c, cl in subs]
                if stroke is not None and same:
                    self.items.append({"k": "shape", "subs": [(c, cl) for c, cl in subs], "fill": fill, "stroke": stroke,
                                       "band": p.get("band", False)})
                    return
                self.items.append({"k": "shape", "subs": fs, "fill": fill, "stroke": None, "band": p.get("band", False)})
        if stroke is not None:
            ss = self.clip_strokes(subs, clip)
            if ss:
                self.items.append({"k": "shape", "subs": ss, "fill": None, "stroke": stroke})

    # ---------------------------------------------------------------- text lines
    def merge_text_lines(self):
        out = []
        cur = None
        for it in self.items:
            if it["k"] != "textrun":
                if cur is not None:
                    out.append(cur)
                    cur = None
                out.append(it)
                continue
            p = it["p"]
            if cur is not None and self.can_join(cur, p):
                cur["runs"].append(p)
            else:
                if cur is not None:
                    out.append(cur)
                cur = {"k": "text", "runs": [p]}
        if cur is not None:
            out.append(cur)
        self.items = out
        for it in self.items:
            if it["k"] == "text":
                self.classify_runs(it)
        self.decide_alignment()

    @staticmethod
    def can_join(line, p):
        last = line["runs"][-1]
        base = max(line["runs"], key=lambda r: r["em"])
        if abs(last["ux"] * p["uy"] - last["uy"] * p["ux"]) > 0.02 or (last["ux"] * p["ux"] + last["uy"] * p["uy"]) < 0:
            return False
        em = max(base["em"], p["em"])
        ex, ey = last["x"] + last["ux"] * last["width"], last["y"] + last["uy"] * last["width"]
        along = (p["x"] - ex) * last["ux"] + (p["y"] - ey) * last["uy"]
        perp = (p["x"] - base["x"]) * base["vx"] + (p["y"] - base["y"]) * base["vy"]
        if abs(perp) > 0.7 * em:
            return False
        same_size = abs(p["em"] - last["em"]) < 0.08 * em
        if same_size and abs(p["em"] - base["em"]) < 0.08 * em:
            # plain continuation (style change inside one label): must touch and share the baseline
            if abs(perp) > 0.12 * em or not (-0.12 * em < along < 0.15 * em):
                return False
            if is_numeric(last["text"]) and is_numeric(p["text"]):
                return False
            # separate labels drawn side by side keep their own boxes; only style changes are joined
            same_style = (last["face"], last["bold"], last["italic"], last["underline"], tuple(last["color"])) ==                          (p["face"], p["bold"], p["italic"], p["underline"], tuple(p["color"]))
            if not same_style:
                return True
            # same style: per-character / split words (letter or space at the junction) belong together
            a, b = last["text"][-1:], p["text"][:1]
            return bool(a) and bool(b) and (a.isalpha() or a.isspace() or a in "-(") and (b.isalpha() or b.isspace() or b in ")-")
        # super/subscript transitions
        return -0.2 * em < along < 0.45 * em

    @staticmethod
    def classify_runs(line):
        runs = line["runs"]
        base = max(runs, key=lambda r: r["em"])
        line["base"] = base
        for r in runs:
            perp = (r["x"] - base["x"]) * base["vx"] + (r["y"] - base["y"]) * base["vy"]
            ratio = r["em"] / base["em"]
            if ratio < 0.9 and perp < -0.1 * base["em"]:
                r["_va"] = "sup"
            elif ratio < 0.9 and perp > 0.06 * base["em"]:
                r["_va"] = "sub"
            else:
                r["_va"] = None
        # spaces from geometric gaps
        texts = []
        prev_end = None
        for r in runs:
            s = r["text"]
            if prev_end is not None:
                gap = (r["x"] - prev_end[0]) * base["ux"] + (r["y"] - prev_end[1]) * base["uy"]
                if gap > 0.28 * base["em"] and not s.startswith(" ") and texts and not texts[-1].endswith(" "):
                    s = " " + s
            texts.append(s)
            prev_end = (r["x"] + r["ux"] * r["width"], r["y"] + r["uy"] * r["width"])
        for r, s in zip(runs, texts):
            r["_text"] = s
        st = runs[0]
        line["sx"], line["sy"] = st["x"], st["y"]
        # total advance from start of first run to end of farthest run
        W = 0.0
        for r in runs:
            a = (r["x"] - st["x"]) * base["ux"] + (r["y"] - st["y"]) * base["uy"]
            W = max(W, a + r["width"])
        line["W"] = W
        # baseline point of the base run projected to the line start
        off = (base["x"] - st["x"]) * base["vx"] + (base["y"] - st["y"]) * base["vy"]
        line["bx"], line["by"] = st["x"] + base["vx"] * off, st["y"] + base["vy"] * off
        line["string"] = "".join(r["_text"] for r in runs)

    def decide_alignment(self):
        lines = [it for it in self.items if it["k"] == "text"]
        for L in lines:
            fl = L["runs"][0]
            if len(L["runs"]) == 1 and fl["align"] in ("c", "r"):
                L["align"] = fl["align"]
            else:
                L["align"] = None
        horiz = [L for L in lines if abs(L["base"]["uy"]) < 0.02 and L["align"] is None]
        for L in horiz:
            em = L["base"]["em"]
            left, right = L["bx"], L["bx"] + L["W"]
            L["_l"], L["_r"] = left, right
        for L in horiz:
            em = L["base"]["em"]
            tol = 0.18 * em
            sameR = [M for M in horiz if M is not L and abs(M["_r"] - L["_r"]) < tol and abs(M["_l"] - L["_l"]) > tol]
            sameL = [M for M in horiz if M is not L and abs(M["_l"] - L["_l"]) < tol and abs(M["_r"] - L["_r"]) > tol]
            numeric = is_numeric(L["string"])
            if sameR and (numeric or not sameL):
                L["align"] = "r"
            elif sameL:
                L["align"] = "l"
        for L in lines:
            if L["align"] is None:
                horiz_ = abs(L["base"]["uy"]) < 0.02
                L["align"] = "l" if (horiz_ and not is_numeric(L["string"]) and len(L["runs"][0]["text"].strip()) > 0
                                     and not L.get("_center_hint")) else "c"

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
        role = "line" if fill is None else "fill"
        if fill is None:
            self.stats["lines"] += 1
        else:
            self.stats["fills"] += 1
        return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="Freeform %d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
                '<a:pathLst><a:path w="%d" h="%d"%s>%s</a:path></a:pathLst></a:custGeom>%s%s</p:spPr></p:sp>') % (
            sid, sid, X0, Y0, W, H, W, H, pattr, "".join(P), fx, lx)

    def color_xml(self, rgb, alpha, role):
        rgb = self.style.color(tuple(rgb), role)
        if hasattr(self.style, "alpha"):
            alpha = self.style.alpha(alpha, role)
        a = ""
        if alpha is not None and alpha < 0.999:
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
        # direction in EMU space (anisotropic map)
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
        h = LINE_H * emu
        cv = h / 2 - ASC * emu
        cx, cy = ax + ux * cu + vx * cv, ay + uy * cu + vy * cv
        bw = W2 + 0.02 * emu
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
            attrs = ' lang="en-US" sz="%d"' % int(round(pt * 100))
            if r["bold"]:
                attrs += ' b="1"'
            else:
                attrs += ' b="0"'
            if r["italic"]:
                attrs += ' i="1"'
            if r["underline"]:
                attrs += ' u="sng"'
            if r.get("_va") == "sup":
                attrs += ' baseline="30000"'
            elif r.get("_va") == "sub":
                attrs += ' baseline="-25000"'
            attrs += ' dirty="0"'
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

def text_poly(p):
    """Approximate outline of a text run (baseline start, direction, width, em)."""
    x, y, ux, uy, vx, vy = p["x"], p["y"], p["ux"], p["uy"], p["vx"], p["vy"]
    w, em = p["width"], p["em"]
    pts = [(x - vx * 0.7 * em, y - vy * 0.7 * em), (x + ux * w - vx * 0.7 * em, y + uy * w - vy * 0.7 * em),
           (x + ux * w + vx * 0.2 * em, y + uy * w + vy * 0.2 * em), (x + vx * 0.2 * em, y + vy * 0.2 * em)]
    return Polygon(pts).buffer(0)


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


def is_numeric(s):
    t = s.strip().replace("−", "-").replace(",", "")
    t = t.rstrip("%°")
    try:
        float(t)
        return True
    except ValueError:
        return False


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

    out = [(0.0,) + at(lo)]
    for pos, c, a in stops:
        if lo < pos < hi:
            out.append(((pos - lo) / span, c, a))
    out.append((1.0,) + at(hi))
    return out
