"""Minimal SVG interpreter producing primitive dictionaries in root user units.

Supports path/line/rect/circle/ellipse/polyline/polygon/text/use/image, nested g with transforms, inline style
and simple class CSS, clipPath (userSpaceOnUse), opacity / fill-opacity / stroke-opacity, dash arrays.
"""
import base64
import io
import math
import re

from lxml import etree
from PIL import Image, ImageColor
from shapely.geometry import Polygon, box, MultiPoint
from shapely.ops import unary_union

from svg_geometry import compose, apply, IDENT

SVGNS = "http://www.w3.org/2000/svg"
XLINK = "http://www.w3.org/1999/xlink"

NAMED = {"black": (0, 0, 0), "white": (255, 255, 255), "red": (255, 0, 0), "green": (0, 128, 0), "blue": (0, 0, 255),
         "gray": (128, 128, 128), "grey": (128, 128, 128), "orange": (255, 165, 0), "yellow": (255, 255, 0),
         "none": None, "transparent": None}


def parse_color(v, current=None):
    if v is None:
        return None
    v = v.strip()
    if v in ("none", "transparent", ""):
        return None
    if v == "currentColor":
        return current
    if v.startswith("url("):
        raise ValueError("paint_server_unsupported: " + v)
    if v.startswith("#"):
        h = v[1:]
        if len(h) == 3:
            h = "".join(c * 2 for c in h)
        if len(h) != 6:
            raise ValueError("unsupported SVG hex color: " + v)
        return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    m = re.fullmatch(r"rgb\(([^)]*)\)", v)
    if m:
        parts = [p.strip() for p in m.group(1).split(",")]
        if len(parts) != 3:
            raise ValueError("unsupported SVG color: " + v)
        return tuple(round(max(0, min(255, number(p[:-1])*255/100 if p.endswith('%') else number(p)))) for p in parts)
    try:
        if v.lower() not in ImageColor.colormap:
            raise ValueError(v)
        return ImageColor.getrgb(v)
    except ValueError as exc:
        raise ValueError("unsupported SVG color: " + v) from exc


def number(value):
    n = float(value)
    if not math.isfinite(n):
        raise ValueError('non-finite SVG value: ' + str(value))
    return n


def length_px(value):
    value = str(value).strip()
    return number(value.removesuffix('px'))


def fraction(value):
    v = str(value).strip()
    return number(v[:-1]) / 100 if v.endswith('%') else number(v)


def opacity(value):
    return max(0., min(1., fraction(value)))


def declarations(body):
    out = {}
    for item in body.split(';'):
        if not item.strip():
            continue
        k, sep, v = item.partition(':')
        k, v = k.strip(), v.strip()
        if not sep or not v or '!' in v:
            raise ValueError('unsupported CSS declaration: ' + item)
        if k == 'font':
            match = re.fullmatch(r'(?:(italic|normal|bold|[1-9]00)\s+)?([\d.]+)px\s+(.+)', v)
            if not match:
                raise ValueError('unsupported CSS font: ' + v)
            modifier, size, family = match.groups()
            out.update({'font-size': size, 'font-family': family, 'font-style': 'italic' if modifier == 'italic' else 'normal',
                        'font-weight': modifier if modifier not in ('italic', None) else 'normal'})
        else:
            out[k] = v
    return out


def local_id(ref, role):
    m = re.fullmatch(r'''url\(\s*(['"]?)#([^\s()'"]+)\1\s*\)''', ref)
    if not m:
        raise ValueError(role + ': ' + ref)
    return m[2]


def parse_transform(s):
    m = IDENT
    if not s:
        return m
    for name, args in re.findall(r"(\w+)\s*\(([^)]*)\)", s):
        a = [number(x) for x in re.split(r"[\s,]+", args.strip()) if x]
        if len(a) not in {'matrix': (6,), 'translate': (1, 2), 'scale': (1, 2), 'rotate': (1, 3), 'skewX': (1,), 'skewY': (1,)}.get(name, ()):
            raise ValueError('unsupported SVG transform: ' + s)
        if name == "matrix":
            t = tuple(a[:6])
        elif name == "translate":
            t = (1, 0, 0, 1, a[0], a[1] if len(a) > 1 else 0)
        elif name == "scale":
            t = (a[0], 0, 0, a[1] if len(a) > 1 else a[0], 0, 0)
        elif name == "rotate":
            r = math.radians(a[0])
            c, s_ = math.cos(r), math.sin(r)
            t = (c, s_, -s_, c, 0, 0)
            if len(a) == 3:
                t = compose(compose((1, 0, 0, 1, -a[1], -a[2]), t), (1, 0, 0, 1, a[1], a[2]))
        elif name == "skewX":
            t = (1, 0, math.tan(math.radians(a[0])), 1, 0, 0)
        elif name == "skewY":
            t = (1, math.tan(math.radians(a[0])), 0, 1, 0, 0)
        else:
            continue
        m = compose(t, m)  # SVG: rightmost applied first -> we accumulate left-to-right as inner transforms
    return m


def parse_transform_list(s):
    """SVG transform list: 'A B' means apply B first, then A. Return affine in our (apply-first, then) convention."""
    if not s:
        return IDENT
    transform = r"(\w+)\s*\(([^)]*)\)"
    if re.sub(transform, '', s).strip(' ,\t\r\n'):
        raise ValueError('unsupported SVG transform: ' + s)
    items = re.findall(transform, s)
    m = IDENT
    for name, args in reversed(items):
        m = compose(m, parse_transform("%s(%s)" % (name, args)))
    return m


TOK = re.compile(r"([MmLlHhVvCcSsQqTtAaZz])|([-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)")


def path_cmds(d):
    if TOK.sub('', d).strip(' ,\r\n\t'):
        raise ValueError('unsupported SVG path token')
    toks = TOK.findall(d)
    if toks and toks[0][0] not in ('m','M'):
        raise ValueError('SVG path must begin with moveto')
    i = 0
    cmd = None
    cx = cy = sx = sy = 0.0
    lcx = lcy = None  # last control point for S/T
    previous = None
    subs = []
    cur = None
    out_c = None

    def nums(k):
        nonlocal i
        vals = []
        while len(vals) < k and i < len(toks) and toks[i][1]:
            vals.append(number(toks[i][1]))
            i += 1
        if len(vals) != k:
            raise ValueError('incomplete SVG path command ' + cmd)
        return vals

    while i < len(toks):
        if toks[i][0]:
            cmd = toks[i][0]
            i += 1
            if cmd in "Zz":
                if cur:
                    subs.append((cur, True))
                    cur = None
                cx, cy = sx, sy
                lcx = lcy = None
                previous = 'Z'
                cmd = None
                continue
        if cmd is None:
            raise ValueError('expected SVG path command')
        rel = cmd.islower()
        C = cmd.upper()
        if C == "M":
            v = nums(2)
            x, y = v
            if rel:
                x += cx; y += cy
            if cur:
                subs.append((cur, False))
            cur = [("M", x, y)]
            cx, cy, sx, sy = x, y, x, y
            cmd = "l" if rel else "L"
            lcx = lcy = None
        elif C in "LHV":
            if C == "L":
                v = nums(2)
                x, y = v
                if rel:
                    x += cx; y += cy
            elif C == "H":
                v = nums(1)
                x, y = (v[0] + cx if rel else v[0]), cy
            else:
                v = nums(1)
                x, y = cx, (v[0] + cy if rel else v[0])
            if cur is None:
                cur = [("M", cx, cy)]
            cur.append(("L", x, y))
            cx, cy = x, y
            lcx = lcy = None
        elif C in "CS":
            if C == "C":
                v = nums(6)
                x1, y1, x2, y2, x, y = v
                if rel:
                    x1 += cx; y1 += cy; x2 += cx; y2 += cy; x += cx; y += cy
            else:
                v = nums(4)
                x2, y2, x, y = v
                if rel:
                    x2 += cx; y2 += cy; x += cx; y += cy
                x1, y1 = (2 * cx - lcx, 2 * cy - lcy) if previous in ("C", "S") and lcx is not None else (cx, cy)
            if cur is None:
                cur = [("M", cx, cy)]
            cur.append(("C", x1, y1, x2, y2, x, y))
            lcx, lcy = x2, y2
            cx, cy = x, y
        elif C in "QT":
            if C == "Q":
                v = nums(4)
                qx, qy, x, y = v
                if rel:
                    qx += cx; qy += cy; x += cx; y += cy
            else:
                v = nums(2)
                x, y = v
                if rel:
                    x += cx; y += cy
                qx, qy = (2 * cx - lcx, 2 * cy - lcy) if previous in ("Q", "T") and lcx is not None else (cx, cy)
            if cur is None:
                cur = [("M", cx, cy)]
            cur.append(("C", cx + 2 / 3 * (qx - cx), cy + 2 / 3 * (qy - cy), x + 2 / 3 * (qx - x), y + 2 / 3 * (qy - y), x, y))
            lcx, lcy = qx, qy
            cx, cy = x, y
        elif C == "A":
            v = nums(7)
            rx, ry, phi, fa, fs, x, y = v
            if fa not in (0,1) or fs not in (0,1):
                raise ValueError('unsupported SVG arc flag/compact arc syntax')
            if rel:
                x += cx; y += cy
            if cur is None:
                cur = [("M", cx, cy)]
            cur.extend(arc_to_cubics(cx, cy, rx, ry, phi, int(fa), int(fs), x, y))
            cx, cy = x, y
            lcx = lcy = None
        else:
            i += 1
        previous = C
    if cur:
        subs.append((cur, False))
    return subs


def arc_to_cubics(x1, y1, rx, ry, phi, fa, fs, x2, y2):
    if (x1, y1) == (x2, y2):
        return []
    if rx == 0 or ry == 0:
        return [("L", x2, y2)]
    p = math.radians(phi)
    cp, sp = math.cos(p), math.sin(p)
    dx, dy = (x1 - x2) / 2, (y1 - y2) / 2
    x1p, y1p = cp * dx + sp * dy, -sp * dx + cp * dy
    rx, ry = abs(rx), abs(ry)
    lam = (x1p / rx) ** 2 + (y1p / ry) ** 2
    if lam > 1:
        rx *= math.sqrt(lam); ry *= math.sqrt(lam)
    num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p
    den = rx * rx * y1p * y1p + ry * ry * x1p * x1p
    co = math.sqrt(max(0, num / den)) if den else 0
    if fa == fs:
        co = -co
    cxp, cyp = co * rx * y1p / ry, -co * ry * x1p / rx
    cx, cy = cp * cxp - sp * cyp + (x1 + x2) / 2, sp * cxp + cp * cyp + (y1 + y2) / 2
    ang = lambda ux, uy, vx, vy: math.atan2(ux * vy - uy * vx, ux * vx + uy * vy)
    t1 = ang(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry)
    dt = ang((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry)
    if not fs and dt > 0:
        dt -= 2 * math.pi
    elif fs and dt < 0:
        dt += 2 * math.pi
    n = max(1, int(math.ceil(abs(dt) / (math.pi / 2))))
    d = dt / n
    out = []
    k = 4 / 3 * math.tan(d / 4)
    for j in range(n):
        a1 = t1 + j * d
        a2 = a1 + d
        e1 = (math.cos(a1), math.sin(a1)); e2 = (math.cos(a2), math.sin(a2))
        P = lambda ex, ey: (cx + rx * ex * cp - ry * ey * sp, cy + rx * ex * sp + ry * ey * cp)
        q1 = P(e1[0] - k * e1[1], e1[1] + k * e1[0])
        q2 = P(e2[0] + k * e2[1], e2[1] - k * e2[0])
        q3 = P(*e2)
        out.append(("C",) + q1 + q2 + q3)
    return out


def tsubs(m, subs):
    out = []
    for cmds, cl in subs:
        nc = []
        for c in cmds:
            if c[0] in ("M", "L"):
                nc.append((c[0],) + apply(m, c[1], c[2]))
            else:
                nc.append(("C",) + apply(m, c[1], c[2]) + apply(m, c[3], c[4]) + apply(m, c[5], c[6]))
        out.append((nc, cl))
    return out


def clipped_polyline(subs, stroke, clip):
    """Intersect the *painted* straight stroke with clip, not its centreline.

    Construct exact polygonal butt/square caps and bevel/miter joins. Round joins
    are eligible only if the entire extra bulge beyond the bevel is clipped away.
    A visible circular boundary, a dash phase or an unsupported subpath is an error.
    """
    if stroke['dash'] or len(subs) != 1 or subs[0][1] or any(c[0] not in ('M','L') for c in subs[0][0]):
        raise ValueError('partial stroke/curve clipping unsupported')
    points = [cmd[1:] for cmd in subs[0][0]]
    hw = stroke['width']/2
    pieces, previous = [], None
    for i, ((x,y), (u,v)) in enumerate(zip(points,points[1:])):
        norm = math.hypot(u-x,v-y)
        if not norm:
            raise ValueError('zero-length clipped stroke unsupported')
        dx, dy = (u-x)/norm, (v-y)/norm
        nx, ny = -dy*hw, dx*hw
        x0, y0, x1, y1 = x, y, u, v
        if stroke['cap'] == 'rnd':
            raise ValueError('partially clipped round-capped stroke unsupported')
        if stroke['cap'] == 'sq':
            if i == 0:
                x0 -= dx*hw; y0 -= dy*hw
            if i == len(points)-2:
                x1 += dx*hw; y1 += dy*hw
        pieces.append(Polygon([(x0+nx,y0+ny),(x1+nx,y1+ny),(x1-nx,y1-ny),(x0-nx,y0-ny)]))
        if previous is not None:
            ax, ay = previous
            cross = ax*dy-ay*dx
            dot = ax*dx+ay*dy
            if 1+dot <= 1e-12:
                raise ValueError('clipped reversing stroke unsupported')
            if cross != 0:
                sign = -1 if cross > 0 else 1
                px, py = -ay*hw*sign, ax*hw*sign
                qx, qy = nx*sign, ny*sign
                p, q = (x+px,y+py), (x+qx,y+qy)
                mx, my = (px+qx)/(1+dot), (py+qy)/(1+dot)
                tip = x+mx,y+my
                pieces.append(Polygon([(x,y),p,q]))
                bulge = Polygon([p,tip,q])
                if stroke['join'] == 'miter' and math.hypot(mx,my) <= 4*hw:  # SVG default miterlimit
                    pieces.append(bulge)
                elif stroke['join'] == 'round' and bulge.intersection(clip).area:
                    raise ValueError('visible round join on partially clipped stroke unsupported')
        previous = dx,dy
    region = unary_union(pieces).intersection(clip)
    out = []
    def rings(g):
        if g.is_empty:
            return
        if g.geom_type == 'Polygon':
            for ring in (g.exterior, *g.interiors):
                coords = list(ring.coords)[:-1]
                out.append(([('M', *coords[0])] + [('L', *p) for p in coords[1:]], True))
        elif hasattr(g, 'geoms'):
            for part in g.geoms:
                rings(part)
    rings(region)
    return out


class SVGDoc:
    INHERIT = ("fill", "stroke", "stroke-width", "fill-opacity", "stroke-opacity", "stroke-dasharray", "stroke-linecap",
               "stroke-linejoin", "font-family", "font-size", "font-weight", "font-style", "text-anchor", "fill-rule", "color",
               "visibility", "color-interpolation", "clip-rule")
    LOCAL = ('opacity', 'display', 'clip-path', 'overflow', 'stop-color', 'stop-opacity', 'baseline-shift')
    _GEOMETRY = {
        'svg': 'width height viewBox preserveAspectRatio version', 'g': '', 'defs': '', 'a': 'href target',
        'use': 'href x y width height', 'symbol': 'viewBox preserveAspectRatio width height x y refX refY',
        'clipPath': 'clipPathUnits', 'path': 'd', 'line': 'x1 x2 y1 y2', 'rect': 'x y width height rx ry',
        'circle': 'cx cy r', 'ellipse': 'cx cy rx ry', 'polyline': 'points', 'polygon': 'points',
        'image': 'x y width height href preserveAspectRatio',
        'linearGradient': 'x1 x2 y1 y2 gradientUnits gradientTransform spreadMethod href', 'stop': 'offset',
    }

    def __init__(self, data):
        parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
        self.root = etree.fromstring(data, parser)
        if self.root.tag != '{%s}svg' % SVGNS:
            raise ValueError("expected an SVG root element")
        vb = self.root.get("viewBox")
        if vb:
            x, y, w, h = [number(v) for v in re.split(r"[\s,]+", vb.strip())]
        else:
            def viewport_length(value):
                match = re.fullmatch(r"\s*([+\-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+\-]?\d+)?)\s*(px|pt|pc|mm|cm|in)?\s*", value)
                if not match:
                    raise ValueError("unsupported viewport length: " + value)
                units = {None: 1, "px": 1, "pt": 96 / 72, "pc": 16, "mm": 96 / 25.4, "cm": 96 / 2.54, "in": 96}
                return float(match.group(1)) * units[match.group(2)]
            w = viewport_length(self.root.get("width", "100"))
            h = viewport_length(self.root.get("height", "100"))
            x = y = 0.0
        if w <= 0 or h <= 0:
            raise ValueError("SVG viewBox must have positive dimensions")
        self.frame_px = (x, y, x + w, y + h)
        self.prims = []
        self.warnings = {}
        self.css = []
        for sheet in self.root.iter('{%s}style' % SVGNS):
            if sheet.get('media') or sheet.get('type', 'text/css') != 'text/css':
                raise ValueError('unsupported conditional SVG stylesheet')
            css = re.sub(r'/\*.*?\*/', '', sheet.text or '', flags=re.S)
            rule = r'([^{}]+)\{([^{}]*)\}'
            if re.sub(rule, '', css).strip():
                raise ValueError('css_selector_unsupported')
            for selectors, body in re.findall(rule, css):
                props = declarations(body)
                for sel in map(str.strip, selectors.split(',')):
                    if sel == '*':
                        self.css.append((0, sel, props))
                    elif re.fullmatch(r'\.[\w-]+', sel):
                        self.css.append((1, sel[1:], props))
                    else:
                        raise ValueError('css_selector_unsupported: ' + sel)
        self.css.sort(key=lambda rule: rule[0])  # stable: specificity, then stylesheet order
        self.ids = {}
        for node in self.root.iter():
            key = node.get('id')
            if key:
                if key in self.ids:
                    raise ValueError('duplicate SVG id: ' + key)
                self.ids[key] = node
        self.active_uses = set()
        self.viewport = (w, h)

    def warn(self, k):
        self.warnings[k] = self.warnings.get(k, 0) + 1

    def style_of(self, el, parent):
        if etree.QName(el).namespace != SVGNS:
            raise ValueError('foreign SVG content unsupported: ' + str(el.tag))
        tag = etree.QName(el).localname
        keys = self.INHERIT + self.LOCAL
        if tag in self._GEOMETRY:
            allowed = set(self._GEOMETRY[tag].split()) | set(keys) | {'id', 'class', 'style', 'transform'}
            for k in el.attrib:
                if k in allowed or k.startswith(('data-', 'aria-')) or k == '{%s}href' % XLINK:
                    continue
                if k == '{http://www.w3.org/XML/1998/namespace}space':
                    continue
                raise ValueError('unsupported SVG attribute on %s: %s' % (tag, k))
        st = {k: v for k, v in parent.items() if k in self.INHERIT}
        specified = {k: el.get(k) for k in keys if el.get(k) is not None}
        classes = (el.get('class') or '').split()
        for _, sel, props in self.css:
            if sel == '*' or sel in classes:
                specified.update(props)
        specified.update(declarations(el.get('style', '')))
        for k, v in specified.items():
            if k not in keys or v in ('inherit', 'unset', 'initial', 'revert') or 'var(' in v:
                raise ValueError('unsupported CSS property/value: %s: %s' % (k, v))
            st[k] = v
        if st.get('color') == 'currentColor':
            st['color'] = parent.get('color', 'black')
        st['opacity'] = opacity(st.get('opacity', 1))  # not inherited: compositing is per element
        for prop, values in {'display': ('inline', 'block', 'none'), 'visibility': ('visible', 'hidden', 'collapse'),
                             'stroke-linecap': ('round', 'butt', 'square'), 'stroke-linejoin': ('round', 'bevel', 'miter'),
                             'fill-rule': ('nonzero', 'evenodd'), 'clip-rule': ('nonzero', 'evenodd'),
                             'color-interpolation': ('sRGB',), 'overflow': ('hidden', 'visible')}.items():
            if prop in st and st[prop] not in values:
                raise ValueError('unsupported CSS %s: %s' % (prop, st[prop]))
        return st

    def definition_style(self, el):
        # Paint servers and clipping geometry inherit from their definition tree,
        # not the element that references them (unlike <use> shadow children).
        st = {}
        for ancestor in reversed(list(el.iterancestors())):
            st = self.style_of(ancestor, st)
        return self.style_of(el, st)

    def clip_geom(self, ref, m):
        if not ref or ref == 'none':
            return None
        cp = self.ids.get(local_id(ref, 'clip_unresolved'))
        if cp is None or cp.tag != '{%s}clipPath' % SVGNS:
            raise ValueError('clip_unresolved: ' + ref)
        if cp.get('clipPathUnits', 'userSpaceOnUse') != 'userSpaceOnUse':
            raise ValueError('clip_units_unsupported')
        cm = compose(parse_transform_list(cp.get('transform')), m)
        style = self.definition_style(cp)
        if style.get('clip-path', 'none') != 'none':
            raise ValueError('nested clipPath reference unsupported')
        polys = []
        for ch in cp:
            if not isinstance(ch.tag, str):
                continue
            tag = etree.QName(ch).localname
            if tag in ('title', 'desc', 'metadata'):
                continue
            st = self.style_of(ch, style)
            if st.get('display') == 'none' or st.get('visibility') in ('hidden', 'collapse'):
                continue
            if st.get('clip-path', 'none') != 'none':
                raise ValueError('nested clipPath reference unsupported')
            subs = self.shape_subs(ch, tag)
            if subs is None or len(subs) > 1:
                raise ValueError('clip_geometry_unsupported: ' + tag)
            transform = compose(parse_transform_list(ch.get('transform')), cm)
            for cmds, _ in tsubs(transform, subs):
                if any(c[0] == 'C' for c in cmds):
                    raise ValueError('curved clip geometry unsupported')
                pts = [c[1:] for c in cmds]
                if len(pts) >= 3:
                    poly = Polygon(pts)
                    if not poly.is_valid:
                        raise ValueError('non-simple clip polygon unsupported')
                    polys.append(poly)
        return unary_union(polys)  # empty clip != no clip

    def shape_subs(self, el, tag):
        f = lambda k, d=0.0: length_px(el.get(k, d))
        if tag == 'rect' and (f('rx') or f('ry')):
            raise ValueError('rounded_rectangle_unsupported')
        if tag == "path":
            return path_cmds(el.get("d", ""))
        if tag == "rect":
            x, y, w, h = f("x"), f("y"), f("width"), f("height")
            if w <= 0 or h <= 0:
                return []
            return [([("M", x, y), ("L", x + w, y), ("L", x + w, y + h), ("L", x, y + h)], True)]
        if tag == "line":
            return [([("M", f("x1"), f("y1")), ("L", f("x2"), f("y2"))], False)]
        if tag in ("polyline", "polygon"):
            v = [number(t) for t in re.split(r"[\s,]+", el.get("points", "").strip()) if t]
            if len(v) % 2:
                raise ValueError('unpaired SVG point coordinate')
            pts = list(zip(v[0::2], v[1::2]))
            if len(pts) < 2:
                return []
            return [([("M",) + pts[0]] + [("L",) + p for p in pts[1:]], tag == "polygon")]
        if tag in ("circle", "ellipse"):
            cx, cy = f("cx"), f("cy")
            rx = f('r') if tag == 'circle' else length_px(el.get('rx', el.get('ry', 0)))
            ry = f('r') if tag == 'circle' else length_px(el.get('ry', el.get('rx', 0)))
            if min(rx, ry) <= 0:
                return []
            k = 0.5522847498
            return [([("M", cx + rx, cy), ("C", cx + rx, cy + k * ry, cx + k * rx, cy + ry, cx, cy + ry),
                      ("C", cx - k * rx, cy + ry, cx - rx, cy + k * ry, cx - rx, cy),
                      ("C", cx - rx, cy - k * ry, cx - k * rx, cy - ry, cx, cy - ry),
                      ("C", cx + k * rx, cy - ry, cx + rx, cy - k * ry, cx + rx, cy)], True)]
        return None

    def run(self):
        st = self.style_of(self.root, {'fill': '#000000', 'color': '#000000'})
        if self.root.getroottree().xpath('//processing-instruction("xml-stylesheet")'):
            raise ValueError('external SVG stylesheet unsupported')
        if st.get('display') != 'none' and st['opacity']:
            first = len(self.prims)
            m = parse_transform_list(self.root.get('transform'))
            self.walk(self.root, m, st, self.clip_geom(st.get('clip-path'), m))
            self.group_alpha(first, st['opacity'])
        return self.prims

    def group_alpha(self, first, factor):
        # Only distribute opacity when no intermediate compositing layer is needed.
        if factor == 1 or first == len(self.prims):
            return
        if len(self.prims) != first + 1:
            raise ValueError('group_opacity_unsupported: multiple independently painted objects')
        p = self.prims[first]
        if p['t'] == 'image':
            p['alpha'] *= factor
            return
        if p['t'] != 'path' or (p.get('fill') and p.get('stroke')):
            raise ValueError('group_opacity_unsupported: overlapping paints or glyphs require compositing')
        paint = p.get('fill') or p.get('stroke')
        if paint:
            if 'grad_abs' in paint:
                paint['grad_abs'] = [(x, c, a*factor) for x,c,a in paint['grad_abs']]
            else:
                paint['alpha'] *= factor

    def symbol(self, el, use, m, inherited, clip):
        st = self.style_of(el, inherited)
        if not st['opacity'] or st.get('display') == 'none':
            return
        if st['opacity'] != 1 or any(el.get(k) for k in ('refX', 'refY', 'x', 'y', 'transform')):
            raise ValueError('unsupported symbol compositing/reference point/transform')
        def size(attr, i):
            v = use.get(attr, el.get(attr, '100%'))
            return fraction(v)*self.viewport[i] if v.endswith('%') else length_px(v)
        w, h = size('width', 0), size('height', 1)
        if min(w, h) <= 0:
            return
        # The instance owns a viewport even when there is no viewBox.
        if st.get('overflow', 'hidden') != 'visible':
            viewport = Polygon([apply(m, x, y) for x, y in ((0, 0), (w, 0), (w, h), (0, h))])
            clip = viewport if clip is None else clip.intersection(viewport)
        if el.get('viewBox'):
            x, y, bw, bh = map(number, re.split(r'[\s,]+', el.get('viewBox').strip()))
            if min(bw, bh) <= 0:
                return
            sx, sy = w/bw, h/bh
            dx = dy = 0
            ar = el.get('preserveAspectRatio', 'xMidYMid meet').strip()
            if ar != 'none':
                match = re.fullmatch(r'x(Min|Mid|Max)Y(Min|Mid|Max)(?:\s+(meet|slice))?', ar)
                if not match:
                    raise ValueError('unsupported symbol preserveAspectRatio: ' + ar)
                sx = sy = (max if match[3] == 'slice' else min)(sx, sy)
                frac = {'Min': 0, 'Mid': .5, 'Max': 1}
                dx, dy = frac[match[1]]*(w-bw*sx), frac[match[2]]*(h-bh*sy)
            m = compose((sx, 0, 0, sy, dx-x*sx, dy-y*sy), m)
            viewport_size = (w/sx, h/sy)
        else:
            viewport_size = (w, h)
        extra = self.clip_geom(st.get('clip-path'), m)
        if extra is not None:
            clip = extra if clip is None else clip.intersection(extra)
        prev, self.viewport = self.viewport, viewport_size
        try:
            self.walk(el, m, st, clip)
        finally:
            self.viewport = prev

    def walk(self, el, m, pst, clip, children=None):
        if clip is not None and clip.is_empty:
            return
        for ch in (el if children is None else children):
            if not isinstance(ch.tag, str):
                continue
            tag = etree.QName(ch).localname
            if tag in ("defs", "clipPath", "style", "title", "desc", "metadata", "mask", "pattern", "linearGradient", "radialGradient", "symbol", "marker"):
                continue
            st = self.style_of(ch, pst)
            if st.get('display') == 'none' or not st['opacity']:
                continue
            first = len(self.prims)
            if tag not in ('g', 'a', 'use', 'text') and st.get('visibility') in ('hidden', 'collapse'):
                continue
            cm = compose(parse_transform_list(ch.get('transform')), m)
            if tag == 'use':
                cm = compose((1, 0, 0, 1, length_px(ch.get('x', 0)), length_px(ch.get('y', 0))), cm)
            c2 = self.clip_geom(st.get('clip-path'), cm)
            child_clip = clip
            if c2 is not None:
                child_clip = c2 if clip is None else clip.intersection(c2)
                if child_clip.is_empty:
                    continue
            if tag in ('g', 'a'):
                if tag == 'a' and (ch.get('href') or ch.get('{%s}href' % XLINK)):
                    raise ValueError('SVG hyperlink unsupported')
                self.walk(ch, cm, st, child_clip)
            elif tag == 'use':
                href = ch.get('href', ch.get('{%s}href' % XLINK, ''))
                if not href.startswith('#') or href[1:] not in self.ids:
                    raise ValueError('unresolved_use: ' + href)
                if href in self.active_uses:
                    raise ValueError('cyclic SVG use: ' + href)
                tgt = self.ids[href[1:]]
                self.active_uses.add(href)
                try:
                    if tgt.tag == '{%s}symbol' % SVGNS:
                        self.symbol(tgt, ch, cm, st, child_clip)
                    elif etree.QName(tgt).localname in ('g', 'use', 'path', 'rect', 'line', 'circle', 'ellipse', 'polyline', 'polygon', 'image', 'text'):
                        self.walk(None, cm, st, child_clip, (tgt,))
                    else:
                        raise ValueError('unsupported use target: ' + tgt.tag)
                finally:
                    self.active_uses.remove(href)
            elif tag == "text":
                self.text(ch, cm, st, child_clip)
            elif tag == 'image':
                self.image(ch, cm, st, child_clip)
            else:
                if any(isinstance(c.tag, str) and etree.QName(c).localname not in ('title','desc','metadata') for c in ch):
                    raise ValueError('unsupported SVG child on ' + tag)
                subs = self.shape_subs(ch, tag)
                if subs is None:
                    raise ValueError('unsupported SVG element: ' + tag)
                if not subs:
                    continue
                self.shape(subs, cm, st, child_clip, tag)
            if tag in ('g', 'a', 'use'):
                self.group_alpha(first, st['opacity'])

    def gradient(self, ref, subs, m, tag, alpha):
        """Preserve SVG stops, including hard edges. Never infer a gradient from adjacent colours."""
        key = local_id(ref, 'paint_server_unsupported')
        seen, attrs, stops = set(), {}, None
        while key is not None:
            el = self.ids.get(key)
            if el is None or el.tag != '{%s}linearGradient' % SVGNS or key in seen:
                raise ValueError('paint_server_unsupported: ' + ref)
            seen.add(key)
            self.definition_style(el)
            for k in ('x1', 'y1', 'x2', 'y2', 'gradientUnits', 'gradientTransform', 'spreadMethod'):
                if k in el.attrib:
                    attrs.setdefault(k, el.get(k))
            children = [e for e in el if isinstance(e.tag, str) and etree.QName(e).localname not in ('desc','title','metadata')]
            if any(e.tag != '{%s}stop' % SVGNS for e in children) or el.get('transform'):
                raise ValueError('unsupported linearGradient content/transform')
            if children and stops is None:
                stops = children
            href = el.get('href', el.get('{%s}href' % XLINK))
            if href is not None and not href.startswith('#'):
                raise ValueError('external gradient reference unsupported')
            key = href[1:] if href is not None else None
        if attrs.get('spreadMethod', 'pad') != 'pad':
            raise ValueError('unsupported gradient spreadMethod')
        samples = []
        for e in stops or ():
            if any(isinstance(c.tag, str) and etree.QName(c).localname not in ('title', 'desc') for c in e):
                raise ValueError('unsupported SVG stop child')
            st = self.definition_style(e)
            val = st.get('stop-color', 'black')
            rgb = parse_color(val, parse_color(st.get('color', 'black')))
            if rgb is None and val != 'transparent':
                raise ValueError('invalid stop-color: ' + val)
            pos = max(samples[-1][0] if samples else 0., opacity(e.get('offset', 0)))
            samples.append((pos, rgb or (0, 0, 0), alpha * opacity(st.get('stop-opacity', 1)) if rgb is not None else 0.))
        if not samples or not any(a for _, _, a in samples):
            return None
        if len(samples) == 1:
            return {'color': samples[0][1], 'alpha': samples[0][2]}
        units = attrs.get('gradientUnits', 'objectBoundingBox')
        if units == 'objectBoundingBox':
            # For rects/ellipses the control hull has the exact axis-aligned bounding box.
            if tag not in ('circle', 'ellipse') and any(c[0] == 'C' for cmds,_ in subs for c in cmds):
                raise ValueError('curved objectBoundingBox gradient unsupported')
            points = [(c[i], c[i+1]) for cmds, _ in subs for c in cmds for i in range(1,len(c),2)]
            xmin, ymin, xmax, ymax = MultiPoint(points).bounds
            if xmin == xmax or ymin == ymax:
                return None
            m = compose((xmax-xmin, 0, 0, ymax-ymin, xmin, ymin), m)
            coord = lambda v, i: fraction(v)
        elif units == 'userSpaceOnUse':
            coord = lambda v, i: fraction(v)*self.viewport[i] if v.endswith('%') else length_px(v)
        else:
            raise ValueError('unsupported gradientUnits: ' + units)
        m = compose(parse_transform_list(attrs.get('gradientTransform')), m)
        x1, y1, x2, y2 = [coord(attrs.get(k, default), i % 2) for i, (k, default) in enumerate(
            [('x1','0%'), ('y1','0%'), ('x2','100%'), ('y2','0%')])]
        vx, vy = x2-x1, y2-y1
        if vx == vy == 0:
            return {'color': samples[-1][1], 'alpha': samples[-1][2]}
        # A gradient is a scalar field. Its level-set normal transforms by inverse transpose,
        # not by the point matrix; testing endpoints alone gives wrong answers for shears.
        a, b, c, d, _, _ = m
        det = a*d-b*c
        if not det:
            raise ValueError('singular gradient transform')
        gx, gy = d*vx-b*vy, a*vy-c*vx
        if abs(gy) <= 1e-14*abs(gx):
            i, axis = 0, 'x'
        elif abs(gx) <= 1e-14*abs(gy):
            i, axis = 1, 'y'
        else:
            raise ValueError('non-axis-aligned linearGradient unsupported')
        start = apply(m, x1, y1)[i]
        end = apply(m, x2, y2)[i]
        abs_stops = [(start+(end-start)*t, rgb, al) for t,rgb,al in samples]
        if end < start:
            abs_stops.reverse()
        return {'color': abs_stops[0][1], 'alpha': 1., 'grad_axis': axis, 'grad_abs': abs_stops}

    def shape(self, subs, m, st, clip, tag):
        cur = parse_color(st.get('color', 'black'))
        fill = st.get('fill', '#000000')
        stroke = parse_color(st.get('stroke'), cur)
        op = st['opacity']
        F = None
        if tag != 'line' and (a := op * opacity(st.get('fill-opacity', 1))):
            if fill.startswith('url('):
                F = self.gradient(fill, subs, m, tag, a)
            elif (rgb := parse_color(fill, cur)) is not None:
                F = {'color': rgb, 'alpha': a}
        S = None
        if stroke is not None:
            if abs(math.hypot(m[0], m[1]) - math.hypot(m[2], m[3])) > 1e-8 or abs(m[0]*m[2] + m[1]*m[3]) > 1e-8:
                raise ValueError('anisotropic_stroke_unsupported')
            det = abs(m[0] * m[3] - m[1] * m[2])
            w = length_px(st.get('stroke-width', 1)) * math.sqrt(det)
            a = op * opacity(st.get('stroke-opacity', 1))
            dash = None
            da = st.get("stroke-dasharray")
            if da and da != "none":
                vals = [length_px(v) * math.sqrt(det) for v in re.split(r"[\s,]+", da.strip()) if v]
                if any(v < 0 for v in vals):
                    raise ValueError('negative SVG dash length')
                dash = vals if vals and any(vals) else None
            cap = {"butt": "flat", "round": "rnd", "square": "sq"}.get(st.get("stroke-linecap", "butt"), "flat")
            join = {"miter": "miter", "round": "round", "bevel": "bevel"}.get(st.get("stroke-linejoin", "miter"), "miter")
            if a > 0 and w > 0:
                S = {"color": stroke, "width": w, "cosmetic": False, "cap": cap, "join": join, "dash": dash, "alpha": a}
        if F is not None and all(len(cmds) <= 2 and all(c[0] in ('M','L') for c in cmds) for cmds,_ in subs):
            F = None  # a two-point tick path has no fill area, even when SVG defaults fill to black
        if F is None and S is None:
            return
        if F is not None and S is not None and op != 1:
            raise ValueError('object_opacity_unsupported: overlapping fill and stroke require compositing')
        rule = 'evenodd' if st.get('fill-rule') == 'evenodd' else 'winding'
        if F is not None and len(subs) > 1:
            raise ValueError('compound_fill_rule_unsupported')
        if clip is not None:
            transformed = tsubs(m, subs)
            hull = MultiPoint([(c[i],c[i+1]) for cmds,_ in transformed for c in cmds for i in range(1,len(c),2)]).convex_hull
            # Conservative envelope includes caps and miter joins; never clip a stroke's
            # centreline in place of its painted area or flatten a partially clipped Bezier.
            envelope = hull.envelope
            if S is not None:
                x0,y0,x1,y1 = hull.bounds
                pad = S['width'] * 4
                envelope = box(x0-pad,y0-pad,x1+pad,y1+pad)
            if clip.covers(envelope):
                clip = None
            elif clip.disjoint(envelope):
                return
            elif S is not None and F is None:
                outline = clipped_polyline(transformed, S, clip)
                if outline:
                    self.prims.append({'t': 'path', 'subs': outline, 'stroke': None, 'rule': 'winding', 'clip': None,
                                       'fill': {'color': S['color'], 'alpha': S['alpha']},
                                       'source_stroke': S, 'source_subs': transformed, 'outlined_clip': True})
                return
            elif S is not None or any(c[0] == 'C' for cmds,_ in subs for c in cmds):
                raise ValueError('partial fill/stroke or curve clipping unsupported')
            else:
                # The legacy builder's loose containment tolerance can retain pixels
                # just outside the clip. Reject this case instead of extending the fill.
                pts = [c[1:] for c in transformed[0][0]]
                if len(pts) < 3:
                    return
                poly = Polygon(pts)
                if not poly.is_valid:
                    raise ValueError('non-simple clipped fill unsupported')
                if not poly.intersection(clip).area:
                    return
                if clip.buffer(.01).covers(poly.envelope) and not clip.covers(poly):
                    raise ValueError('sub-tolerance clipping unsupported')
        # SVG implicitly closes open subpaths for filling, not for stroking.
        if F is not None and S is not None and any(not closed for _, closed in subs):
            self.prims.append({"t": "path", "subs": tsubs(m, [(c, True) for c, _ in subs]),
                               "stroke": None, "fill": F, "rule": rule, "clip": clip})
            self.prims.append({"t": "path", "subs": tsubs(m, subs),
                               "stroke": S, "fill": None, "rule": rule, "clip": clip})
        else:
            painted = [(c, True) for c, _ in subs] if F is not None else subs
            primitive = {'t': 'path', 'subs': tsubs(m, painted), 'stroke': S, 'fill': F, 'rule': rule, 'clip': clip}
            if tag in ('circle', 'ellipse') and clip is None:
                # Endpoints of the four cubic quadrants are exact, even though the
                # cubic controls would only approximate the ellipse. Hand the native
                # builder the analytic extents whenever the projected axes align.
                cmds = subs[0][0]
                cx, cy = cmds[1][-2], cmds[0][-1]
                rx, ry = cmds[0][1]-cx, cmds[1][-1]-cy
                a,b,c,d,_,_ = m
                ex, ey = math.hypot(a*rx,c*ry), math.hypot(b*rx,d*ry)
                if abs(a*b*rx**2+c*d*ry**2) <= 1e-14*ex*ey:
                    x,y = apply(m, cx, cy)
                    primitive['ellipse_bbox'] = (x-ex, y-ey, x+ex, y+ey)
                else:
                    raise ValueError('rotated ellipse unsupported')
            self.prims.append(primitive)

    def text(self, el, m, st, clip):
        from svg_native_text import parse_label
        label = parse_label(el, m, st, clip, self, parse_color)
        if label is not None:
            self.prims.append(label)

    def image(self, el, m, st, clip):
        href = el.get('href', el.get('{%s}href' % XLINK, ''))
        mm = re.fullmatch(r'data:image/[^;]+;base64,(.*)', href, re.S)
        if not mm:
            raise ValueError('image_external or unsupported image encoding')
        if any(isinstance(c.tag, str) and etree.QName(c).localname not in ('title','desc','metadata') for c in el):
            raise ValueError('unsupported SVG image child')
        with Image.open(io.BytesIO(base64.b64decode(mm.group(1)))) as source:
            if getattr(source, 'n_frames', 1) != 1:
                raise ValueError('animated image unsupported')
            im = source.convert('RGBA')
        x, y = length_px(el.get('x', 0)), length_px(el.get('y', 0))
        w, h = length_px(el.get('width', im.width)), length_px(el.get('height', im.height))
        if min(w,h) <= 0:
            return
        ar = el.get('preserveAspectRatio', 'xMidYMid meet').strip()
        if ar != 'none':
            match = re.fullmatch(r'x(Min|Mid|Max)Y(Min|Mid|Max)(?:\s+(meet|slice))?', ar)
            if not match:
                raise ValueError('unsupported image preserveAspectRatio: ' + ar)
            slice_ = match[3] == 'slice'
            scale = (max if slice_ else min)(w/im.width, h/im.height)
            iw, ih = scale*im.width, scale*im.height
            if slice_:
                viewport = Polygon([apply(m, xx, yy) for xx, yy in ((x,y),(x+w,y),(x+w,y+h),(x,y+h))])
                clip = viewport if clip is None else clip.intersection(viewport)
            frac = {'Min': 0, 'Mid': .5, 'Max': 1}
            x += frac[match[1]]*(w-iw)
            y += frac[match[2]]*(h-ih)
            w, h = iw, ih
        # The native picture builder evaluates clipping in image coordinates;
        # rectilinear crops and rotations are representable, arbitrary masks/shear are not.
        self.prims.append({'t': 'image', 'rgba': im, 'p0': apply(m, x, y), 'p1': apply(m, x+w, y),
                           'p2': apply(m, x, y+h), 'clip': clip, 'alpha': st['opacity']})


def parse(data):
    d = SVGDoc(data)
    d.run()
    return d
