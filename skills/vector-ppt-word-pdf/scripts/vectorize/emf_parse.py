"""GDI interpreter for EMF files: turns the record stream into primitives in device coordinates.

Primitives (dicts):
  path : {'t':'path', 'subs':[(cmds, closed)], 'stroke':{...}|None, 'fill':{...}|None, 'rule':'evenodd'|'winding', 'clip':geom|None}
         cmds: [('M',x,y), ('L',x,y), ('C',x1,y1,x2,y2,x3,y3)]
  text : {'t':'text', 'text':str, 'x','y' (baseline start), 'ux','uy' (unit baseline direction), 'em' (device units),
          'adv':[per-char advances], 'width', 'face', 'bold', 'italic', 'underline', 'color', 'align':'l'|'c'|'r', 'clip'}
  image: {'t':'image', 'rgba': PIL.Image, 'p0','p1','p2' (device coords of image top-left, top-right, bottom-left), 'clip'}
Colors are (r, g, b) tuples; alpha is a float 0..1.
"""
import io
import math
import struct

import numpy as np
from PIL import Image
from shapely.geometry import Polygon, MultiPolygon, box
from shapely.ops import unary_union
from shapely.validation import make_valid

# ---------------------------------------------------------------- helpers

def colorref(v):
    return (v & 0xFF, (v >> 8) & 0xFF, (v >> 16) & 0xFF)


def compose(x, y):
    """Affine apply x then y. Affines are (a,b,c,d,e,f): X = a*x + c*y + e, Y = b*x + d*y + f."""
    a1, b1, c1, d1, e1, f1 = x
    a2, b2, c2, d2, e2, f2 = y
    return (a1 * a2 + b1 * c2, a1 * b2 + b1 * d2, c1 * a2 + d1 * c2, c1 * b2 + d1 * d2,
            e1 * a2 + f1 * c2 + e2, e1 * b2 + f1 * d2 + f2)


IDENT = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def apply(m, x, y):
    return (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])


def lin(m, x, y):
    return (m[0] * x + m[2] * y, m[1] * x + m[3] * y)


def geom_valid(g):
    if g is None:
        return None
    if not g.is_valid:
        g = make_valid(g)
    return g


STOCK = {
    0: ("brush", {"style": 0, "color": (255, 255, 255)}),
    1: ("brush", {"style": 0, "color": (192, 192, 192)}),
    2: ("brush", {"style": 0, "color": (128, 128, 128)}),
    3: ("brush", {"style": 0, "color": (64, 64, 64)}),
    4: ("brush", {"style": 0, "color": (0, 0, 0)}),
    5: ("brush", {"style": 1}),
    6: ("pen", {"style": 0, "geometric": False, "width": 0, "color": (255, 255, 255)}),
    7: ("pen", {"style": 0, "geometric": False, "width": 0, "color": (0, 0, 0)}),
    8: ("pen", {"style": 5, "geometric": False, "width": 0, "color": (0, 0, 0)}),
    10: ("font", {"height": -12, "esc": 0, "weight": 400, "italic": 0, "underline": 0, "face": "Courier New"}),
    11: ("font", {"height": -12, "esc": 0, "weight": 400, "italic": 0, "underline": 0, "face": "Courier New"}),
    12: ("font", {"height": -12, "esc": 0, "weight": 400, "italic": 0, "underline": 0, "face": "Arial"}),
    13: ("font", {"height": -16, "esc": 0, "weight": 700, "italic": 0, "underline": 0, "face": "System"}),
    14: ("font", {"height": -16, "esc": 0, "weight": 400, "italic": 0, "underline": 0, "face": "System"}),
    16: ("font", {"height": -16, "esc": 0, "weight": 400, "italic": 0, "underline": 0, "face": "Courier New"}),
    17: ("font", {"height": -11, "esc": 0, "weight": 400, "italic": 0, "underline": 0, "face": "Segoe UI"}),
    18: ("brush", {"style": 0, "color": (255, 255, 255)}),
    19: ("pen", {"style": 0, "geometric": False, "width": 0, "color": (0, 0, 0)}),
}

# font vertical metrics (ascent, descent, as fraction of em) used for TA_TOP / TA_BOTTOM and cell heights
FONT_METRICS = {
    "graphik": (1.113, 0.252),
    "arial": (0.905, 0.212),
    "calibri": (0.750, 0.250),
    "times new roman": (0.891, 0.216),
    "symbol": (1.005, 0.220),
}


def font_metrics(face):
    f = (face or "").lower()
    for k, v in FONT_METRICS.items():
        if f.startswith(k):
            return v
    return (0.905, 0.212)


def font_style(font):
    """DrawingML only has a bold switch. Use named faces for intermediate weights."""
    face = font.get('face', '').strip()
    name = ' '.join(face.casefold().split())
    weight = font.get('weight', 0)
    if name in ('graphik', 'graphik regular') and weight == 600:
        return 'Graphik Semibold', False
    # A named weight does not also require synthetic bold. Use suffixes, not
    # substring matching (e.g. 'Blackadder ITC' is not a named Black weight).
    suffixes = {100: ('thin',), 200: ('extralight', 'extra light', 'ultralight'),
                300: ('light',), 500: ('medium',),
                600: ('semibold', 'semi bold', 'demibold', 'demi bold'),
                700: ('bold',), 800: ('extrabold', 'extra bold', 'ultrabold'),
                900: ('black', 'heavy')}
    base = name.removesuffix(' italic').removesuffix(' oblique').replace('-', ' ')
    for nominal, suffix in sorted(((n, s) for n, names in suffixes.items() for s in names),
                                  key=lambda item: -len(item[1])):
        if base.endswith(' ' + suffix):
            if weight not in (0, 400, nominal):
                raise ValueError('unsupported conflicting EMF font face/weight: %s / %d' % (face, weight))
            return face, False
    if weight in (0, 400):
        return face, False
    if weight == 700 and name not in ('graphik', 'graphik regular'):
        return face, True
    raise ValueError('unsupported EMF font weight without a matching named face: %s / %d' % (face, weight))


# ---------------------------------------------------------------- DIB decoding

def decode_dib(rec, off_bmi, cb_bmi, off_bits, cb_bits, usage=0, pal_fallback=None):
    """Return (PIL RGBA image top-down, palette list or None, raw index array or None)."""
    hdr = rec[off_bmi:off_bmi + cb_bmi]
    bisize = struct.unpack_from("<I", hdr, 0)[0]
    if bisize == 12:  # BITMAPCOREHEADER
        w, h, planes, bpp = struct.unpack_from("<HHHH", hdr, 4)
        comp, clrused = 0, 0
        palsize = 3
    else:
        w, h, planes, bpp, comp, sizeimg, xp, yp, clrused, clrimp = struct.unpack_from("<iiHHIIiiII", hdr, 4)
        palsize = 4
    topdown = h < 0
    h = abs(h)
    bits = rec[off_bits:off_bits + cb_bits]
    if comp in (4, 5):  # JPEG / PNG
        im = Image.open(io.BytesIO(bits)).convert("RGBA")
        return im, None, None
    pal = None
    idx = None
    if bpp <= 8:
        n = clrused or (1 << bpp)
        pal = []
        base = bisize
        for k in range(n):
            if usage == 0 and base + palsize * k + 3 <= len(hdr):
                bq, gq, rq = hdr[base + palsize * k], hdr[base + palsize * k + 1], hdr[base + palsize * k + 2]
                pal.append((rq, gq, bq))
            else:
                pal.append(pal_fallback[k] if pal_fallback and k < len(pal_fallback) else ((0, 0, 0) if k == 0 else (255, 255, 255)))
    stride = ((w * bpp + 31) // 32) * 4
    if comp == 1 or comp == 2:  # RLE: decode simply
        arr = np.zeros((h, w), dtype=np.uint8)
        x = y = 0
        i = 0
        b = bits
        while i + 1 < len(b):
            c, v = b[i], b[i + 1]
            i += 2
            if c > 0:
                for k in range(c):
                    if x < w and y < h:
                        arr[y, x] = v if comp == 1 else ((v >> 4) if k % 2 == 0 else (v & 15))
                    x += 1
            else:
                if v == 0:
                    x = 0; y += 1
                elif v == 1:
                    break
                elif v == 2:
                    x += b[i]; y += b[i + 1]; i += 2
                else:
                    if comp == 1:
                        for k in range(v):
                            if x < w and y < h:
                                arr[y, x] = b[i + k]
                            x += 1
                        i += v + (v & 1)
                    else:
                        nb = (v + 1) // 2
                        for k in range(v):
                            byte = b[i + k // 2]
                            if x < w and y < h:
                                arr[y, x] = (byte >> 4) if k % 2 == 0 else (byte & 15)
                            x += 1
                        i += nb + (nb & 1)
        idx = arr
        topdown = False
    else:
        need = stride * h
        if len(bits) < need:
            bits = bits + b"\x00" * (need - len(bits))
        raw = np.frombuffer(bits[:need], dtype=np.uint8).reshape(h, stride)
        if bpp == 1:
            idx = np.unpackbits(raw, axis=1)[:, :w]
        elif bpp == 4:
            hi = raw >> 4
            lo = raw & 15
            idx = np.stack([hi, lo], axis=2).reshape(h, -1)[:, :w]
        elif bpp == 8:
            idx = raw[:, :w]
        elif bpp == 24:
            px = raw[:, :w * 3].reshape(h, w, 3)
            rgb = px[:, :, ::-1]
        elif bpp == 32:
            px = raw[:, :w * 4].reshape(h, w, 4)
            if comp == 3:
                rm, gm, bm = struct.unpack_from("<III", hdr, bisize)
                v = px.view("<u4").reshape(h, w)
                def ext(m):
                    if m == 0:
                        return np.zeros((h, w), np.uint8)
                    sh = (m & -m).bit_length() - 1
                    mx = m >> sh
                    return ((v & m) >> sh).astype(np.float64) * 255.0 / mx
                rgb = np.stack([ext(rm), ext(gm), ext(bm)], axis=2).astype(np.uint8)
            else:
                rgb = px[:, :, 2::-1] if False else px[:, :, [2, 1, 0]]
        elif bpp == 16:
            v = raw[:, :w * 2].view("<u2").reshape(h, w).astype(np.uint32)
            if comp == 3:
                rm, gm, bm = struct.unpack_from("<III", hdr, bisize)
            else:
                rm, gm, bm = 0x7C00, 0x03E0, 0x001F
            def ext(m):
                sh = (m & -m).bit_length() - 1
                mx = m >> sh
                return ((v & m) >> sh).astype(np.float64) * 255.0 / mx
            rgb = np.stack([ext(rm), ext(gm), ext(bm)], axis=2).astype(np.uint8)
        else:
            raise ValueError("bpp %d" % bpp)
    if idx is not None:
        p = np.array(pal + [(0, 0, 0)] * max(0, 256 - len(pal)), dtype=np.uint8)
        rgb = p[np.clip(idx, 0, 255)]
    if not topdown:
        rgb = rgb[::-1]
        if idx is not None:
            idx = idx[::-1]
    alpha = np.full(rgb.shape[:2] + (1,), 255, np.uint8)
    im = Image.fromarray(np.concatenate([np.ascontiguousarray(rgb), alpha], axis=2), "RGBA")
    return im, pal, idx


# ---------------------------------------------------------------- DC state

# Millimetres per logical unit (LOMETRIC through TWIPS). ISOTROPIC
# begins with LOMETRIC extents, but permits the extent records to change them.
MM_PER_UNIT = {2: .1, 3: .01, 4: .254, 5: .0254, 6: 25.4 / 1440}


class DC:
    def __init__(self, ppmm):
        self.ppmm = ppmm
        self.wt = IDENT
        self.mapmode = 1
        self.win_org = (0.0, 0.0)
        self.win_ext = (1.0, 1.0)
        self.vp_org = (0.0, 0.0)
        self.vp_ext = (1.0, 1.0)
        self.pen = STOCK[7][1]
        self.brush = STOCK[0][1]
        self.font = STOCK[13][1]
        self.text_color = (0, 0, 0)
        self.bk_color = (255, 255, 255)
        self.bk_mode = 2
        self.text_align = 0
        self.fill_mode = 1
        self.rop2 = 13
        self.clip = None
        self.cur = (0.0, 0.0)
        self.miter = 10.0

    def copy(self):
        d = DC.__new__(DC)
        d.__dict__.update(self.__dict__)
        return d

    def set_mapmode(self, mode, dev_px, dev_mm):
        if not 1 <= mode <= 8:
            raise ValueError('unsupported EMF mapping mode %d' % mode)
        if mode == 1:
            self.win_ext = self.vp_ext = (1, 1)
        elif 2 <= mode <= 7:
            # GDI fixed modes: 0.1 mm, 0.01 mm, 0.01 in, 0.001 in, 1/1440 in.
            # ISOTROPIC initially uses LOMETRIC extents, until explicitly changed.
            mm_per_unit = MM_PER_UNIT.get(mode, MM_PER_UNIT[2])
            if mode != 7 or self.mapmode != 7:
                self.win_ext = tuple(max(1, round(mm / mm_per_unit)) for mm in dev_mm)
                self.vp_ext = (dev_px[0], -dev_px[1])
        self.mapmode = mode

    def page2dev(self):
        if 2 <= self.mapmode <= 6:
            mm = MM_PER_UNIT[self.mapmode]
            sx, sy = self.ppmm[0] * mm, -self.ppmm[1] * mm
        else:
            sx, sy = (v / w for v, w in zip(self.vp_ext, self.win_ext))
        if self.mapmode == 7:  # equal physical lengths, not necessarily equal pixel counts
            mm = min(abs(sx) / self.ppmm[0], abs(sy) / self.ppmm[1])
            sx, sy = math.copysign(mm * self.ppmm[0], sx), math.copysign(mm * self.ppmm[1], sy)
        return (sx, 0.0, 0.0, sy, self.vp_org[0] - self.win_org[0] * sx, self.vp_org[1] - self.win_org[1] * sy)

    def M(self):
        return compose(self.wt, self.page2dev())


# ---------------------------------------------------------------- interpreter

class EMF:
    def __init__(self, data):
        self.data = data
        t, s = struct.unpack_from("<II", data, 0)
        if t != 1:
            raise ValueError("not EMF")
        self.bounds = struct.unpack_from("<4i", data, 8)
        self.frame = struct.unpack_from("<4i", data, 24)
        self.dev_px = struct.unpack_from("<2i", data, 72)
        self.dev_mm = struct.unpack_from("<2i", data, 80)
        # nSize includes optional strings and pixel-format data; their bytes
        # are not the szlMicrometers fields of an extended fixed header.
        ndesc, desc_off = struct.unpack_from('<II', data, 60)
        fixed_end = min(s, desc_off) if ndesc else s
        if fixed_end >= 100:
            cbpf, pf_off = struct.unpack_from('<II', data, 88)
            if cbpf:
                fixed_end = min(fixed_end, pf_off)
        um = struct.unpack_from('<2i', data, 100) if fixed_end >= 108 else None
        mm = tuple(v / 1000 for v in um) if um and min(um) > 0 else self.dev_mm
        if min(*self.dev_px, *mm) <= 0:
            raise ValueError('invalid EMF reference device dimensions')
        self.ppmm = tuple(px / size for px, size in zip(self.dev_px, mm))
        self.device_size_mm = mm
        f = self.frame
        # frame in device pixels (inclusive-inclusive in 0.01 mm)
        self.frame_px = (f[0] / 100.0 * self.ppmm[0], f[1] / 100.0 * self.ppmm[1],
                         f[2] / 100.0 * self.ppmm[0], f[3] / 100.0 * self.ppmm[1])
        self.prims = []
        self.warnings = {}

    def warn(self, k):
        self.warnings[k] = self.warnings.get(k, 0) + 1

    # -- emit helpers
    def pen_style(self, dc):
        p = dc.pen
        st = p.get("style", 0) & 0xF
        if st == 5 or dc.rop2 == 11:
            return None
        M = dc.M()
        det = abs(M[0] * M[3] - M[1] * M[2])
        scale = math.sqrt(det) if det > 0 else 1.0
        if p.get("geometric") and p.get("width", 0) > 0:
            w = p["width"] * scale
            cosmetic = False
        elif (not p.get("geometric")) and p.get("width", 0) > 1:
            w = p["width"] * scale
            cosmetic = False
        else:
            w = 1.0
            cosmetic = True
        full = p.get("style", 0)
        cap = {0: "rnd", 0x100: "sq", 0x200: "flat"}.get(full & 0xF00, "rnd")
        join = {0: "round", 0x1000: "bevel", 0x2000: "miter"}.get(full & 0xF000, "round")
        if cosmetic:
            cap, join = "flat", "miter"
        dash = None
        if st in (1, 2, 3, 4):
            dash = {1: "dash", 2: "dot", 3: "dashdot", 4: "dashdotdot"}[st]
        elif st == 7 and p.get("user"):
            dash = [v * (scale if p.get("geometric") else 1.0) for v in p["user"]]
        return {"color": p.get("color", (0, 0, 0)), "width": w, "cosmetic": cosmetic, "cap": cap, "join": join,
                "dash": dash, "alpha": 1.0}

    def brush_fill(self, dc):
        b = dc.brush
        if dc.rop2 == 11:
            return None
        st = b.get("style", 0)
        if st == 1:
            return None
        if st == 0:
            return {"color": b["color"], "alpha": 1.0}
        if st == 2:
            return {"color": b["color"], "alpha": 1.0, "hatch": b.get("hatch", 0),
                    "bk": dc.bk_color if dc.bk_mode == 2 else None}
        if st in (3, 5, 6):
            return {"color": b.get("color", (0, 0, 0)), "alpha": b.get("coverage", 1.0), "pattern": True}
        return {"color": b.get("color", (0, 0, 0)), "alpha": 1.0}

    def emit_path(self, dc, subs, stroke, fill):
        if not subs:
            return
        if dc.rop2 == 9:  # R2_MASKPEN: part of the XOR / mask / XOR transparency idiom
            tr = self._st.get("trick")
            b = dc.brush
            if tr and tr["stage"] in ("xor", "and") and b.get("style") in (3, 5, 6, 0):
                cov = b.get("coverage", 1.0) if b.get("style") != 0 else (0.0 if b.get("color") == (255, 255, 255) else 1.0)
                tr["stage"] = "and"
                tr.setdefault("shapes", []).append((subs, cov, dc.clip, "evenodd" if dc.fill_mode == 1 else "winding"))
            else:
                self.warn("maskpen_unpaired")
            return
        if stroke is None and fill is None:
            return
        self.prims.append({"t": "path", "subs": subs, "stroke": stroke, "fill": fill,
                           "rule": "evenodd" if dc.fill_mode == 1 else "winding", "clip": dc.clip})

    def pts(self, M, arr):
        return [apply(M, x, y) for x, y in arr]

    # -- clip helpers
    def set_clip(self, dc, geom, mode):
        geom = geom_valid(geom)
        if mode == 5:  # COPY
            dc.clip = geom
        elif mode == 1:  # AND
            dc.clip = geom if dc.clip is None else geom_valid(dc.clip.intersection(geom))
        elif mode == 2:  # OR
            dc.clip = None if dc.clip is None else geom_valid(dc.clip.union(geom))
        elif mode == 4:  # DIFF
            if dc.clip is not None:
                dc.clip = geom_valid(dc.clip.difference(geom))
            else:
                self.warn("clip_diff_noclip")
        elif mode == 3:  # XOR
            dc.clip = geom if dc.clip is None else geom_valid(dc.clip.symmetric_difference(geom))

    # -- main loop
    def run(self):
        d = self.data
        dc = DC(self.ppmm)
        stack = []
        objs = {}
        path = None  # list of [cmds, closed] while bracket open
        in_path = False
        last_path = None
        trick = None  # pattern-transparency state
        i = 0
        n = len(d)
        saw_eof = False
        while i + 8 <= n:
            t, s = struct.unpack_from("<II", d, i)
            if s < 8 or s % 4 or i + s > n:
                raise ValueError("invalid or truncated EMF record at byte %d" % i)
            r = d[i:i + s]
            i += s
            if t == 14:
                saw_eof = True
                break
            try:
                self.record(t, r, dc_holder := [dc], stack, objs)
            except _Handled as h:
                pass
            # record() may swap dc via holder
            dc = dc_holder[0]
            # path & trick handled inside via attributes
        if not saw_eof:
            raise ValueError("EMF EOF record missing or truncated")
        if self._st['mask'] is not None or self._st['trick'] is not None:
            raise ValueError('incomplete EMF raster operation sequence')
        return self.prims

    # The record handler is a method with access to mutable state through self._st
    def record(self, t, r, holder, stack, objs):
        dc = holder[0]
        st = self._st
        u32 = lambda o: struct.unpack_from("<I", r, o)[0]
        i32 = lambda o: struct.unpack_from("<i", r, o)[0]
        if t in (9, 11):
            if dc.mapmode in (7, 8):  # fixed modes ignore extent records
                ext = struct.unpack_from('<2i', r, 8)
                if 0 in ext:
                    raise ValueError('invalid zero EMF mapping extent')
                setattr(dc, 'win_ext' if t == 9 else 'vp_ext', ext)
        elif t == 10:
            dc.win_org = (float(i32(8)), float(i32(12)))
        elif t in (31, 32):  # SCALEVIEWPORTEXTEX, SCALEWINDOWEXTEX
            if dc.mapmode in (7, 8):
                xn, xd, yn, yd = struct.unpack_from('<4i', r, 8)
                if not xd or not yd:
                    raise ValueError('invalid EMF mapping scale denominator')
                attr = 'vp_ext' if t == 31 else 'win_ext'
                x, y = getattr(dc, attr)
                ext = tuple(math.trunc(v) for v in (x * xn / xd, y * yn / yd))
                if 0 in ext:
                    raise ValueError('invalid zero scaled EMF mapping extent')
                setattr(dc, attr, ext)
        elif t == 12:
            dc.vp_org = (float(i32(8)), float(i32(12)))
        elif t == 17:
            dc.set_mapmode(u32(8), self.dev_px, self.device_size_mm)
        elif t == 18:
            dc.bk_mode = u32(8)
        elif t == 19:
            dc.fill_mode = u32(8)
        elif t == 20:
            dc.rop2 = u32(8)
        elif t == 22:
            dc.text_align = u32(8)
        elif t == 24:
            dc.text_color = colorref(u32(8))
        elif t == 25:
            dc.bk_color = colorref(u32(8))
        elif t == 27:  # MOVETOEX
            dc.cur = (float(i32(8)), float(i32(12)))
            if st["in_path"]:
                st["path"].append([[("M",) + apply(dc.M(), *dc.cur)], False])
        elif t == 29:
            self.warn("excludecliprect")
        elif t == 30:  # INTERSECTCLIPRECT (logical)
            l, tp, rr, b = struct.unpack_from("<4i", r, 8)
            M = dc.M()
            cs = [apply(M, l, tp), apply(M, rr, tp), apply(M, rr, b), apply(M, l, b)]
            g = Polygon(cs)
            self.set_clip(dc, g if g.area > 0 else box(0, 0, 0, 0), 1)
        elif t == 33:
            stack.append(dc.copy())
        elif t == 34:
            k = i32(8)
            if k < 0 and len(stack) >= -k:
                for _ in range(-k - 1):
                    stack.pop()
                holder[0] = stack.pop()
            elif k > 0 and len(stack) >= k:
                holder[0] = stack[k - 1]
                del stack[k - 1:]
        elif t == 35:
            dc.wt = struct.unpack_from("<6f", r, 8)
        elif t == 36:
            x = struct.unpack_from("<6f", r, 8)
            mode = u32(32)
            if mode == 1:
                dc.wt = IDENT
            elif mode == 2:
                dc.wt = compose(x, dc.wt)
            elif mode == 3:
                dc.wt = compose(dc.wt, x)
            elif mode == 4:
                dc.wt = x
            else:
                raise ValueError('unsupported EMF world transform mode %d' % mode)
        elif t == 115:  # SETLAYOUT changes the DC coordinate system
            if u32(8) != 0:
                raise ValueError('unsupported EMF DC layout flags 0x%x' % u32(8))
        elif t == 37:  # SELECTOBJECT
            h = u32(8)
            if h & 0x80000000:
                k = h & 0x7FFFFFFF
                if k in STOCK:
                    kind, o = STOCK[k]
                    setattr(dc, kind, o)
            elif h in objs:
                kind, o = objs[h]
                if kind in ("pen", "brush", "font"):
                    setattr(dc, kind, o)
        elif t == 40:
            objs.pop(u32(8), None)
        elif t == 38:  # CREATEPEN
            ih, style, wx, wy, col = struct.unpack_from("<IIiiI", r, 8)
            objs[ih] = ("pen", {"style": style, "geometric": False, "width": wx, "color": colorref(col)})
        elif t == 95:  # EXTCREATEPEN
            ih, offb, cbb, offbits, cbbits, style, width, bstyle, col, hatch, ne = struct.unpack_from("<IIIIIIIIIII", r, 8)
            user = list(struct.unpack_from("<%dI" % ne, r, 52)) if ne else None
            objs[ih] = ("pen", {"style": style, "geometric": bool(style & 0x10000), "width": width, "color": colorref(col),
                                "user": user, "bstyle": bstyle})
        elif t == 39:  # CREATEBRUSHINDIRECT
            ih, bs, col, hatch = struct.unpack_from("<IIII", r, 8)
            objs[ih] = ("brush", {"style": bs, "color": colorref(col), "hatch": hatch})
        elif t in (93, 94):  # CREATEMONOBRUSH / CREATEDIBPATTERNBRUSHPT
            ih, usage, offbmi, cbbmi, offbits, cbbits = struct.unpack_from("<IIIIII", r, 8)
            try:
                im, pal, idx = decode_dib(r, offbmi, cbbmi, offbits, cbbits, usage if t == 94 else 1,
                                          pal_fallback=[dc.text_color, dc.bk_color])
                a = np.asarray(im.convert("RGB")).astype(np.int32)
                lum = a.sum(axis=2)
                cover = float((lum < 3 * 128).mean())
                mean = tuple(int(v) for v in a.reshape(-1, 3).mean(axis=0))
            except Exception:
                cover, mean = 0.5, (128, 128, 128)
            objs[ih] = ("brush", {"style": 5, "coverage": cover, "color": mean, "mono": t == 93})
        elif t == 82:  # EXTCREATEFONTINDIRECTW
            ih = u32(8)
            h, w, esc, ori, wt = struct.unpack_from("<iiiii", r, 12)
            it, ul, so = r[32], r[33], r[34]
            face = r[40:104].decode("utf-16-le", "replace").split("\x00")[0]
            objs[ih] = ("font", {"height": h, "width": w, "esc": esc, "ori": ori, "weight": wt, "italic": it,
                                 "underline": ul, "strike": so, "face": face})
        elif t == 58:
            dc.miter = float(u32(8))
        elif t == 59:  # BEGINPATH
            st["in_path"] = True
            st["path"] = []
        elif t == 60:
            st["in_path"] = False
        elif t == 68:
            st["in_path"] = False
            st["path"] = []
        elif t == 61:  # CLOSEFIGURE
            if st["path"]:
                st["path"][-1][1] = True
        elif t in (62, 63, 64):  # FILLPATH, STROKEANDFILLPATH, STROKEPATH
            subs = [(c, cl or t != 64) for c, cl in st["path"] if len(c) > 1]
            if t == 64:
                subs = [(c, cl) for c, cl in st["path"] if len(c) > 1]
            stroke = self.pen_style(dc) if t in (63, 64) else None
            fill = self.brush_fill(dc) if t in (62, 63) else None
            self.emit_path(dc, subs, stroke, fill)
            st["path"] = []
        elif t == 67:  # SELECTCLIPPATH
            mode = u32(8)
            polys = []
            for c, cl in st["path"]:
                pts = flatten(c)
                if len(pts) >= 3:
                    polys.append(Polygon(pts))
            if polys:
                g = polys[0]
                for p in polys[1:]:
                    g = g.symmetric_difference(p) if dc.fill_mode == 1 else g.union(p)
                self.set_clip(dc, g, mode)
            st["path"] = []
        elif t == 75:  # EXTSELECTCLIPRGN
            cb, mode = struct.unpack_from("<II", r, 8)
            if cb == 0 or len(r) < 48:
                if mode == 5:
                    dc.clip = None
            else:
                cnt = u32(24)
                rects = [struct.unpack_from("<4i", r, 48 + 16 * k) for k in range(cnt)]
                g = unary_union([box(a, b_, c, e) for a, b_, c, e in rects]) if rects else box(0, 0, 0, 0)
                self.set_clip(dc, g, mode)
        elif t in (85, 86, 87, 88, 89, 2, 3, 4, 5, 6):
            sixteen = t >= 85
            cnt = u32(24)
            fmt = "<%dh" % (2 * cnt) if sixteen else "<%di" % (2 * cnt)
            raw = struct.unpack_from(fmt, r, 28)
            pts = list(zip(raw[0::2], raw[1::2]))
            base = t - 83 if sixteen else t  # map 16-bit types onto 2..6
            self.poly(dc, base, pts, st)
        elif t in (90, 91, 7, 8):
            sixteen = t >= 90
            npoly, cnt = struct.unpack_from("<II", r, 24)
            counts = struct.unpack_from("<%dI" % npoly, r, 32)
            o = 32 + 4 * npoly
            fmt = "<%dh" % (2 * cnt) if sixteen else "<%di" % (2 * cnt)
            raw = struct.unpack_from(fmt, r, o)
            pts = list(zip(raw[0::2], raw[1::2]))
            k = 0
            groups = []
            for c in counts:
                groups.append(pts[k:k + c])
                k += c
            closed = t in (91, 8)
            M = dc.M()
            subs = [([("M",) + apply(M, *g[0])] + [("L",) + apply(M, *p) for p in g[1:]], closed) for g in groups if len(g) > 1]
            if st["in_path"]:
                st["path"].extend([[c, cl] for c, cl in subs])
            else:
                self.emit_path(dc, subs, self.pen_style(dc), self.brush_fill(dc) if closed else None)
        elif t == 54:  # LINETO
            p = (float(i32(8)), float(i32(12)))
            M = dc.M()
            if st["in_path"]:
                if not st["path"] or st["path"][-1][1]:
                    st["path"].append([[("M",) + apply(M, *dc.cur)], False])
                st["path"][-1][0].append(("L",) + apply(M, *p))
            else:
                self.emit_path(dc, [([("M",) + apply(M, *dc.cur), ("L",) + apply(M, *p)], False)], self.pen_style(dc), None)
            dc.cur = p
        elif t in (42, 43, 44):  # ELLIPSE, RECTANGLE, ROUNDRECT
            l, tp, rr, b = struct.unpack_from("<4i", r, 8)
            M = dc.M()
            if t == 43:
                cmds = [("M",) + apply(M, l, tp), ("L",) + apply(M, rr, tp), ("L",) + apply(M, rr, b), ("L",) + apply(M, l, tp if False else b)]
                cmds = [("M",) + apply(M, l, tp), ("L",) + apply(M, rr, tp), ("L",) + apply(M, rr, b), ("L",) + apply(M, l, b)]
            elif t == 42:
                cmds = ellipse_cmds(M, l, tp, rr, b)
            else:
                self.warn("roundrect_approximated")
                cmds = [("M",) + apply(M, l, tp), ("L",) + apply(M, rr, tp), ("L",) + apply(M, rr, b), ("L",) + apply(M, l, b)]
            if st["in_path"]:
                st["path"].append([cmds, True])
            else:
                self.emit_path(dc, [(cmds, True)], self.pen_style(dc), self.brush_fill(dc))
        elif t == 76 or t == 77:  # BITBLT / STRETCHBLT
            self.bitblt(dc, r, t, st)
        elif t == 79:  # PLGBLT: the destination is already specified by three corners
            corners = struct.unpack_from('<6i', r, 24)
            xs, ys, w, h = struct.unpack_from('<4i', r, 48)
            if struct.unpack_from('<6f', r, 64) != IDENT:
                raise ValueError('unsupported EMF PlgBlt source transform')
            usage, bmi, nbmi, bits, nbits = struct.unpack_from('<5I', r, 92)
            if any(struct.unpack_from('<4I', r, 124)):
                raise ValueError('unsupported masked EMF PlgBlt')
            if min(w,h) <= 0 or not nbmi or not nbits:
                raise ValueError('invalid EMF PlgBlt bitmap source')
            im, _, _ = decode_dib(r, bmi, nbmi, bits, nbits, usage)
            if xs < 0 or ys < 0 or xs+w > im.width or ys+h > im.height:
                raise ValueError('EMF PlgBlt source rectangle outside bitmap')
            quad = self.pts(dc.M(), zip(corners[::2], corners[1::2]))
            self.emit_image(dc, im.crop((xs,ys,xs+w,ys+h)), None, 0xcc0020, *quad)
        elif t == 118:  # GRADIENTFILL: the record, unlike adjacent rectangles, establishes intent
            self.gradient(dc, r)
        elif t == 81:  # STRETCHDIBITS
            self.stretchdib(dc, r, st)
        elif t == 84:  # EXTTEXTOUTW
            self.text(dc, r)
        elif t == 83:
            self.warn("exttextouta")
        elif t in (45, 46, 47, 55, 56, 92):
            self.warn("arc_or_polydraw_%d" % t)
        elif t in (65, 66):
            self.warn("flatten_widen")
        elif t != 1:  # Header is handled in __init__; do not silently discard unknown records.
            self.warn("unsupported_record_%d" % t)

    # -- polylines etc.
    def poly(self, dc, base, pts, st):
        M = dc.M()
        P = [apply(M, x, y) for x, y in pts]
        if base == 2:  # POLYBEZIER
            if len(P) < 4:
                return
            cmds = [("M",) + P[0]]
            for k in range(1, len(P) - 2, 3):
                cmds.append(("C",) + P[k] + P[k + 1] + P[k + 2])
            if st["in_path"]:
                st["path"].append([cmds, False])
            else:
                self.emit_path(dc, [(cmds, False)], self.pen_style(dc), None)
        elif base == 3:  # POLYGON
            if len(P) < 2:
                return
            cmds = [("M",) + P[0]] + [("L",) + p for p in P[1:]]
            if st["in_path"]:
                st["path"].append([cmds, True])
            else:
                self.emit_path(dc, [(cmds, True)], self.pen_style(dc), self.brush_fill(dc))
        elif base == 4:  # POLYLINE
            if len(P) < 2:
                return
            cmds = [("M",) + P[0]] + [("L",) + p for p in P[1:]]
            if st["in_path"]:
                st["path"].append([cmds, False])
            else:
                self.emit_path(dc, [(cmds, False)], self.pen_style(dc), None)
        elif base in (5, 6):  # POLYBEZIERTO / POLYLINETO
            start = apply(M, *dc.cur)
            if base == 5:
                segs = [("C",) + P[k] + P[k + 1] + P[k + 2] for k in range(0, len(P) - 2, 3)]
            else:
                segs = [("L",) + p for p in P]
            if st["in_path"]:
                if not st["path"] or st["path"][-1][1]:
                    st["path"].append([[("M",) + start], False])
                st["path"][-1][0].extend(segs)
            else:
                self.emit_path(dc, [([("M",) + start] + segs, False)], self.pen_style(dc), None)
            if pts:
                dc.cur = (float(pts[-1][0]), float(pts[-1][1]))

    def gradient(self, dc, r):
        nv, ng, mode = struct.unpack_from('<III', r, 24)
        if mode not in (0, 1):
            raise ValueError('unsupported EMF gradient mesh mode %d (only rectangles supported)' % mode)
        end = 36 + nv * 16
        if end + ng * 8 > len(r):
            raise ValueError('truncated EMF gradient mesh')
        M = dc.M()
        for j in range(ng):
            lo, hi = struct.unpack_from('<II', r, end + 8*j)
            if max(lo, hi) >= nv:
                raise ValueError('invalid EMF gradient vertex index')
            a, b = [struct.unpack_from('<ii4H', r, 36 + 16*i) for i in (lo, hi)]
            x, y = a[:2]; X, Y = b[:2]
            if x == X or y == Y:
                continue
            p0, p1, p2, p3 = [apply(M, *p) for p in ((x,y), (X,y), (X,Y), (x,Y))]
            # The colour is constant along the other edge of the rectangle.
            along, across = (p1, p3) if mode == 0 else (p3, p1)
            if across[0] == p0[0] and along[0] != p0[0]:
                axis, k = 'x', 0
            elif across[1] == p0[1] and along[1] != p0[1]:
                axis, k = 'y', 1
            else:
                raise ValueError('unsupported oblique or degenerate EMF gradient')
            # GradientFill ignores TRIVERTEX.Alpha. RGB uses the high byte of COLOR16.
            stops = sorted((v[k], tuple(c >> 8 for c in vertex[2:5]), 1.)
                           for v, vertex in ((p0, a), (along, b)))
            cmds = [('M', *p0), ('L', *p1), ('L', *p2), ('L', *p3)]
            self.prims.append({'t': 'path', 'subs': [(cmds, True)], 'stroke': None,
                               'fill': {'color': stops[0][1], 'grad_abs': stops, 'grad_axis': axis},
                               'rule': 'winding', 'clip': dc.clip, 'band': True})

    # -- raster ops
    def dest_quad(self, dc, x, y, cx, cy):
        M = dc.M()
        return apply(M, x, y), apply(M, x + cx, y), apply(M, x, y + cy)

    def bitblt(self, dc, r, t, st):
        xd, yd, cxd, cyd, rop, xs, ys = struct.unpack_from("<iiiiIii", r, 24)
        xform = struct.unpack_from("<6f", r, 52)
        bk, usage, offbmi, cbbmi, offbits, cbbits = struct.unpack_from("<IIIIII", r, 76)
        p0, p1, p2 = self.dest_quad(dc, xd, yd, cxd, cyd)
        quadkey = p0 + p1 + p2
        if cbbmi == 0:
            b = dc.brush
            if rop == 0x5A0049:  # PATINVERT
                tr = self._st.get("trick")
                if tr and tr['position'] != len(self.prims):
                    raise ValueError('interleaved EMF pattern raster operation changes paint order')
                if tr and tr["stage"] == "and" and tr["key"] == quadkey and b.get("style") == 0 and b["color"] == tr["color"]:
                    if tr.get("shapes"):
                        for subs, cov, clip, rule in tr["shapes"]:
                            self.prims.append({"t": "path", "subs": [(c, True) for c, cl in subs], "stroke": None,
                                               "fill": {"color": tr["color"], "alpha": cov}, "rule": rule,
                                               "clip": clip})
                    else:
                        cmds = [("M",) + p0, ("L",) + p1, ("L",) + (p1[0] + p2[0] - p0[0], p1[1] + p2[1] - p0[1]), ("L",) + p2]
                        self.prims.append({"t": "path", "subs": [(cmds, True)], "stroke": None,
                                           "fill": {"color": tr["color"], "alpha": tr["alpha"]}, "rule": "winding",
                                           "clip": dc.clip, "band": True})
                    self._st["trick"] = None
                elif b.get("style") == 0:
                    if tr is not None:
                        raise ValueError('unpaired EMF pattern raster operation')
                    self._st['trick'] = {'stage': 'xor', 'key': quadkey, 'color': b['color'],
                                         'position': len(self.prims)}
                else:
                    self.warn("patinvert_nonsolid")
            elif rop == 0xA000C9:  # DPa with pattern
                tr = self._st.get("trick")
                if tr and tr["stage"] == "xor" and tr["key"] == quadkey:
                    cov = b.get("coverage", 1.0) if b.get("style") in (3, 5, 6) else (0.0 if b.get("color") == (255, 255, 255) else 1.0)
                    tr["stage"] = "and"
                    tr["alpha"] = cov
                else:
                    self.warn("dpa_unpaired")
            elif rop == 0xF00021:  # PATCOPY
                f = self.brush_fill(dc)
                if f:
                    cmds = [("M",) + p0, ("L",) + p1, ("L",) + (p1[0] + p2[0] - p0[0], p1[1] + p2[1] - p0[1]), ("L",) + p2]
                    self.prims.append({"t": "path", "subs": [(cmds, True)], "stroke": None, "fill": f, "rule": "winding", "clip": dc.clip})
            elif rop == 0x000042 or rop == 0xFF0062:
                col = (0, 0, 0) if rop == 0x42 else (255, 255, 255)
                cmds = [("M",) + p0, ("L",) + p1, ("L",) + (p1[0] + p2[0] - p0[0], p1[1] + p2[1] - p0[1]), ("L",) + p2]
                self.prims.append({"t": "path", "subs": [(cmds, True)], "stroke": None, "fill": {"color": col, "alpha": 1.0}, "rule": "winding", "clip": dc.clip})
            elif rop == 0xAA0029:
                pass
            else:
                self.warn("bitblt_rop_%x" % rop)
            return
        if xform != IDENT:
            raise ValueError('unsupported EMF blit source transform')
        try:
            im, pal, idx = decode_dib(r, offbmi, cbbmi, offbits, cbbits, usage)
        except Exception as e:
            self.warn("bitblt_decode")
            return
        if t == 77:
            cxs, cys = struct.unpack_from("<ii", r, 100)
        else:
            cxs, cys = cxd, cyd
        if min(cxs, cys) <= 0:
            raise ValueError('unsupported nonpositive EMF blit source extent')
        if xs < 0 or ys < 0 or xs+cxs > im.width or ys+cys > im.height:
            raise ValueError('EMF blit source rectangle outside bitmap')
        im = im.crop((xs, ys, xs + cxs, ys + cys))
        self.emit_image(dc, im, idx, rop, p0, p1, p2)

    def stretchdib(self, dc, r, st):
        xd, yd, xs, ys, cxs, cys, offbmi, cbbmi, offbits, cbbits, usage, rop, cxd, cyd = struct.unpack_from("<iiiiiiIIIIIIii", r, 24)
        if cbbmi == 0:
            return
        try:
            im, pal, idx = decode_dib(r, offbmi, cbbmi, offbits, cbbits, usage)
        except Exception:
            self.warn("stretchdib_decode")
            return
        # source rect is in DIB coordinates with origin at bottom-left for bottom-up DIBs; our image is top-down
        H = im.size[1]
        if min(cxs, cys) <= 0:
            raise ValueError('unsupported nonpositive EMF DIB source extent')
        hdr_h = 1 if struct.unpack_from('<I', r, offbmi)[0] == 12 else struct.unpack_from('<i', r, offbmi + 8)[0]
        if hdr_h > 0:
            top = H - (ys + cys)
        else:
            top = ys
        if xs < 0 or top < 0 or xs+cxs > im.width or top+cys > im.height:
            raise ValueError('EMF DIB source rectangle outside bitmap')
        crop = im.crop((xs, top, xs + cxs, top + cys))
        cidx = None
        if idx is not None:
            cidx = idx[top:top + cys, xs:xs + cxs]
        p0, p1, p2 = self.dest_quad(dc, xd, yd, cxd, cyd)
        self.emit_image(dc, crop, cidx, rop, p0, p1, p2)

    def emit_image(self, dc, im, idx, rop, p0, p1, p2):
        st = self._st
        key = p0 + p1 + p2
        if rop == 0xEE0086:  # SRCPAINT: remember as mask candidate (mono: white = transparent? see below)
            if st.get('mask') is not None:
                raise ValueError('unpaired EMF bitmap mask')
            st['mask'] = (key, im, len(self.prims), dc.clip)
            return
        if rop == 0x8800C6:  # SRCAND
            m = st.get("mask")
            if m and m[0] == key:
                if len(self.prims) != m[2] or dc.clip is not m[3]:
                    raise ValueError('interleaved EMF bitmap mask changes paint order or clip')
                if m[1].size != im.size:
                    raise ValueError('unsupported EMF bitmap mask with differing source size')
                mask_rgb = np.asarray(m[1].convert('RGB'))
                opaque = (mask_rgb == 255).all(axis=2)
                clear = (mask_rgb == 0).all(axis=2)
                a = np.asarray(im).copy()
                if not (opaque | (clear & (a[:, :, :3] == 255).all(axis=2))).all():
                    raise ValueError('destination-dependent EMF bitmap mask')
                a[:, :, 3] = np.where(opaque, 255, 0).astype(np.uint8)
                im = Image.fromarray(a, "RGBA")
                st["mask"] = None
            else:
                raise ValueError('unsupported unpaired EMF bitmap SRCAND')
        elif rop != 0xCC0020:
            raise ValueError('unsupported EMF bitmap raster operation 0x%x' % rop)
        self.prims.append({"t": "image", "rgba": im, "p0": p0, "p1": p1, "p2": p2, "clip": dc.clip})

    # -- text
    def text(self, dc, r):
        gm, exs, eys = struct.unpack_from("<Iff", r, 24)
        x, y, nc, offs, opt = struct.unpack_from("<iiIII", r, 36)
        rcl = struct.unpack_from("<4i", r, 56)
        offdx = struct.unpack_from("<I", r, 72)[0]
        if nc == 0:
            return
        if opt & 0x10:  # ETO_GLYPH_INDEX is not UTF-16 text.
            self.warn("glyph_index_text_unsupported")
            return
        if opt & 0x4:
            self.warn("text_clip_unsupported")
        s = r[offs:offs + 2 * nc].decode("utf-16-le", "replace")
        f = dc.font
        M = dc.M()
        # DrawingML's text box below supports rotation and uniform scaling,
        # not reflected glyphs or an arbitrary affine font matrix. In particular
        # an upward metric Y axis must not silently flip TA_TOP positioning.
        if (M[0]*M[3] - M[1]*M[2] <= 0 or
                not math.isclose(M[0], M[3], rel_tol=1e-7, abs_tol=1e-10) or
                not math.isclose(M[1], -M[2], rel_tol=1e-7, abs_tol=1e-10)):
            raise ValueError('unsupported reflected or nonuniform EMF text mapping')
        esc = f.get("esc", 0) / 10.0
        a = math.radians(esc)
        ulog = (math.cos(a), -math.sin(a))
        vlog = (math.sin(a), math.cos(a))
        ud = lin(M, *ulog)
        vd = lin(M, *vlog)
        su = math.hypot(*ud) or 1.0
        sv = math.hypot(*vd) or 1.0
        ux, uy = ud[0] / su, ud[1] / su
        h = f.get("height", -12)
        asc_r, desc_r = font_metrics(f.get("face"))
        if h < 0:
            em = -h
        elif h > 0:
            em = h / (asc_r + desc_r)
        else:
            em = 12
        em_dev = em * sv
        if offdx:
            if opt & 0x2000:
                vals = struct.unpack_from("<%di" % (2 * nc), r, offdx)
                adv = [vals[2 * k] * su for k in range(nc)]
            else:
                adv = [v * su for v in struct.unpack_from("<%di" % nc, r, offdx)]
        else:
            adv = [0.55 * em_dev] * nc
        if adv and adv[-1] == 0:  # Origin writes the last character of a run with a zero advance
            adv[-1] = 0.55 * em_dev
        width = sum(adv)
        if dc.text_align & 1:
            px, py = apply(M, *dc.cur)
        else:
            px, py = apply(M, x, y)
        ta = dc.text_align
        hal = ta & 6
        align = "l"
        if hal == 6:
            px -= ux * width / 2; py -= uy * width / 2; align = "c"
        elif hal == 2:
            px -= ux * width; py -= uy * width; align = "r"
        val = ta & 24
        vx, vy = vd[0] / sv, vd[1] / sv
        if val == 0:  # TA_TOP: baseline below ref by ascent
            px += vx * asc_r * em_dev; py += vy * asc_r * em_dev
        elif val == 8:  # TA_BOTTOM
            px -= vx * desc_r * em_dev; py -= vy * desc_r * em_dev
        if opt & 0x2 and rcl[2] > rcl[0]:  # ETO_OPAQUE background rectangle
            cmds = [("M",) + apply(M, rcl[0], rcl[1]), ("L",) + apply(M, rcl[2], rcl[1]), ("L",) + apply(M, rcl[2], rcl[3]), ("L",) + apply(M, rcl[0], rcl[3])]
            self.prims.append({"t": "path", "subs": [(cmds, True)], "stroke": None, "fill": {"color": dc.bk_color, "alpha": 1.0}, "rule": "winding", "clip": dc.clip, "textbg": True})
        if dc.text_align & 1:
            dc.cur = (dc.cur[0] + width / su * ulog[0], dc.cur[1] + width / su * ulog[1])
        if dc.rop2 == 11:
            return
        face, bold = font_style(f)
        self.prims.append({"t": "text", "text": s, "x": px, "y": py, "ux": ux, "uy": uy, "vx": vx, "vy": vy,
                           "em": em_dev, "adv": adv, "width": width, "face": face,
                           "bold": bold, "italic": bool(f.get("italic")),
                           "underline": bool(f.get("underline")), "color": dc.text_color, "align": align,
                           "clip": dc.clip})


class _Handled(Exception):
    pass


def ellipse_cmds(M, l, t, r, b):
    cx, cy = (l + r) / 2.0, (t + b) / 2.0
    rx, ry = (r - l) / 2.0, (b - t) / 2.0
    k = 0.5522847498
    P = lambda x, y: apply(M, x, y)
    return [("M",) + P(cx + rx, cy),
            ("C",) + P(cx + rx, cy + k * ry) + P(cx + k * rx, cy + ry) + P(cx, cy + ry),
            ("C",) + P(cx - k * rx, cy + ry) + P(cx - rx, cy + k * ry) + P(cx - rx, cy),
            ("C",) + P(cx - rx, cy - k * ry) + P(cx - k * rx, cy - ry) + P(cx, cy - ry),
            ("C",) + P(cx + k * rx, cy - ry) + P(cx + rx, cy - k * ry) + P(cx + rx, cy)]


def flatten(cmds, steps=12):
    out = []
    cx = cy = 0.0
    for c in cmds:
        if c[0] in ("M", "L"):
            cx, cy = c[1], c[2]
            out.append((cx, cy))
        elif c[0] == "C":
            x1, y1, x2, y2, x3, y3 = c[1:]
            for k in range(1, steps + 1):
                tt = k / steps
                mt = 1 - tt
                out.append((mt ** 3 * cx + 3 * mt * mt * tt * x1 + 3 * mt * tt * tt * x2 + tt ** 3 * x3,
                            mt ** 3 * cy + 3 * mt * mt * tt * y1 + 3 * mt * tt * tt * y2 + tt ** 3 * y3))
            cx, cy = x3, y3
    return out


def parse(data):
    e = EMF(data)
    e._st = {"in_path": False, "path": [], "trick": None, "mask": None}
    e.run()
    return e
