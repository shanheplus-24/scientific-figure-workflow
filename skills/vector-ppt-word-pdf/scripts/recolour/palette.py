"""Colour tools for the house palette (profile key "colour"): sRGB / CIELAB / CIE LCh, LCh interpolation between
neighbouring palette colours, white / black mixes to a target lightness, the one grey and its mixes, tints, ordered
series, graded bands, classed-map colours and continuous colour maps.

Rules implemented here (all values come from the profile):
  * no added colours: more levels than palette colours -> CIE LCh interpolation between neighbours, hue on the short arc;
  * lighter / darker variants: the colour mixed with white or black in sRGB until its CIELAB L equals the target L;
  * the one grey colour.grey; lighter / darker greys are its sRGB mixes with white / black;
  * tints: colour.tint_fraction of the colour + white, pre-mixed to an opaque colour;
  * graded bands: ordered levels use the fixed series picks; more than six use the LCh path;
  * classed maps: the palette plus the LCh midpoints of neighbours (6 -> 11 classes);
  * continuous maps: evenly spaced nodes, pchip in RGB (makeContinuousCmap of untitled.m), nodes = colour.raster_palette.

Library (scripts/ on sys.path):
    from recolour.palette import lch_path, lch_mix, mix_to_L, over_white, tint, grades, class_colours, continuous_cmap
    lch_path(["1D72B2", ...], n) -> n hex colours evenly spaced along the LCh path through the palette

Command line:
    python palette.py [--profile default] [--series N] [--grades HEX ...] [--classes N] [--mix-to-L HEX L]
                      [--swatch out.png] [--selftest]
  --swatch writes an opaque preview of the palette, greys, tints, series picks, classes and the continuous map.
"""
import argparse
import itertools
import json
import math
import sys
from pathlib import Path

import numpy as np

SCRIPTS = Path(__file__).resolve().parent.parent
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

WHITE = "FFFFFF"
BLACK = "000000"


# ---------------------------------------------------------------- conversions
def norm_hex(h):
    h = str(h).strip().lstrip("#").upper()
    if len(h) != 6 or any(c not in "0123456789ABCDEF" for c in h):
        raise ValueError(f"not a 6-digit hex colour: {h!r}")
    return h


def h2rgb(h):
    h = norm_hex(h)
    return np.array([int(h[i:i + 2], 16) for i in (0, 2, 4)], float)


def rgb2h(rgb):
    return "".join(f"{int(round(min(max(float(v), 0.0), 255.0))):02X}" for v in np.asarray(rgb, float).reshape(3))


def srgb_to_lin(c):
    """sRGB 0-1 -> linear 0-1 (arrays)."""
    c = np.asarray(c, float)
    return np.where(c <= 0.04045, c / 12.92, ((c + 0.055) / 1.055) ** 2.4)


def lin_to_srgb(c):
    c = np.clip(np.asarray(c, float), 0, 1)
    return np.where(c <= 0.0031308, 12.92 * c, 1.055 * c ** (1 / 2.4) - 0.055)


_M = np.array([[0.4124, 0.3576, 0.1805], [0.2126, 0.7152, 0.0722], [0.0193, 0.1192, 0.9505]])
_MI = np.array([[3.2406, -1.5372, -0.4986], [-0.9689, 1.8758, 0.0415], [0.0557, -0.2040, 1.0570]])
_WP = np.array([0.95047, 1.0, 1.08883])


def rgb_to_lab(rgb):
    """sRGB 0-255 (..., 3) -> CIELAB (..., 3), D65."""
    xyz = srgb_to_lin(np.asarray(rgb, float) / 255.0) @ _M.T / _WP
    f = np.where(xyz > 216 / 24389, np.cbrt(xyz), (24389 / 27 * xyz + 16) / 116)
    return np.stack([116 * f[..., 1] - 16, 500 * (f[..., 0] - f[..., 1]), 200 * (f[..., 1] - f[..., 2])], -1)


def lab_to_rgb(lab):
    """CIELAB (..., 3) -> sRGB 0-255 float, clipped to the gamut."""
    lab = np.asarray(lab, float)
    fy = (lab[..., 0] + 16) / 116
    fx, fz = fy + lab[..., 1] / 500, fy - lab[..., 2] / 200
    inv = lambda f: np.where(f ** 3 > 216 / 24389, f ** 3, (116 * f - 16) / (24389 / 27))
    xyz = np.stack([inv(fx), inv(fy), inv(fz)], -1) * _WP
    return lin_to_srgb(xyz @ _MI.T) * 255.0


def lab_of(h):
    return rgb_to_lab(h2rgb(h))


def lch_of(h):
    """(L, C, h in degrees 0-360) of a hex colour."""
    L, a, b = lab_of(h)
    return float(L), float(math.hypot(a, b)), float(math.degrees(math.atan2(b, a)) % 360)


def from_lch(L, C, h_deg):
    r = math.radians(h_deg)
    return rgb2h(lab_to_rgb([L, C * math.cos(r), C * math.sin(r)]))


def delta_e(h1, h2):
    """CIE76 colour difference."""
    return float(np.linalg.norm(lab_of(h1) - lab_of(h2)))


def hue_dist(h1, h2):
    d = abs(h1 - h2) % 360
    return min(d, 360 - d)


# ---------------------------------------------------------------- mixes
def lch_mix(c0, c1, f):
    """Colour at fraction f from c0 to c1 in CIE LCh, hue along the short arc."""
    L0, C0, h0 = lch_of(c0)
    L1, C1, h1 = lch_of(c1)
    if C0 < 1e-6:
        h0 = h1
    if C1 < 1e-6:
        h1 = h0
    dh = (h1 - h0 + 180) % 360 - 180
    return from_lch(L0 + (L1 - L0) * f, C0 + (C1 - C0) * f, h0 + dh * f)


def lch_at(palette, t):
    """Colour at t in [0, 1] along the palette (nodes evenly spaced), LCh between neighbours."""
    pal = [norm_hex(c) for c in palette]
    if len(pal) == 1:
        return pal[0]
    x = min(max(float(t), 0.0), 1.0) * (len(pal) - 1)
    i = min(int(x), len(pal) - 2)
    f = x - i
    if f < 1e-9:
        return pal[i]
    if f > 1 - 1e-9:
        return pal[i + 1]
    return lch_mix(pal[i], pal[i + 1], f)


def lch_path(palette_hex_list, n):
    """n colours evenly spaced along the LCh path through the palette (both ends included)."""
    n = int(n)
    if n < 1:
        return []
    if n == 1:
        return [norm_hex(palette_hex_list[0])]
    return [lch_at(palette_hex_list, k / (n - 1)) for k in range(n)]


def mix_to_L(h, L_target):
    """h mixed with white (lighter) or black (darker) in sRGB until its CIELAB L equals L_target."""
    S = h2rgb(h)
    Ls = float(rgb_to_lab(S)[0])
    if abs(L_target - Ls) < 1e-6:
        return norm_hex(h)
    end = np.full(3, 255.0) if L_target > Ls else np.zeros(3)
    lo, hi = 0.0, 1.0
    for _ in range(50):
        w = (lo + hi) / 2
        Lw = float(rgb_to_lab(S + w * (end - S))[0])
        if (Lw < L_target) == (L_target > Ls):
            lo = w
        else:
            hi = w
    return rgb2h(S + (lo + hi) / 2 * (end - S))


def over_white(h, alpha):
    """The opaque colour that h at opacity alpha shows over a white page (sRGB compositing, as PowerPoint)."""
    a = min(max(float(alpha), 0.0), 1.0)
    return rgb2h(h2rgb(h) * a + 255.0 * (1 - a))


def tint(h, fraction):
    """fraction of h + (1 - fraction) white, pre-mixed (the single light-background tint)."""
    return over_white(h, fraction)


def shown_L(h, alpha=None):
    """CIELAB L the colour shows over white."""
    return lch_of(over_white(h, alpha) if alpha is not None else h)[0]


def is_neutral(h, neutral_C=8.0):
    return lch_of(h)[1] < neutral_C


# ---------------------------------------------------------------- profile helpers
def cfg(profile):
    return profile["colour"]


def palette_of(profile, raster=False):
    return [norm_hex(c) for c in cfg(profile)["raster_palette" if raster else "palette"]]


def grey_of(profile):
    return norm_hex(cfg(profile)["grey"])


def grey_share(profile, share):
    """The grey mixed with white: share = fraction of grey (E5E6EA ~ 0.30 of A9ADBA)."""
    return over_white(grey_of(profile), share)


def grey_to_L(profile, L):
    return mix_to_L(grey_of(profile), L)


def series_colours(profile, n):
    from house_profile import series_colours as _sc
    return [norm_hex(c) for c in _sc(profile, int(n))]


def pair_colours(profile):
    pal = palette_of(profile)
    return [pal[i - 1] for i in cfg(profile)["pair"]]


def bar_colours(profile, n):
    bars = cfg(profile).get("bars", {})
    if str(n) not in bars:
        raise KeyError(f"profile colour.bars has no rule for {n} groups (only {sorted(bars)})")
    return [norm_hex(c) for c in bars[str(n)]]


def tint_role(profile, role):
    """Tint for a profile role, palette index (1-based) or hex; returns (tint, pure anchor). The default profile
    has no grey-background role: grey is reserved for bars, not generic backgrounds."""
    c = cfg(profile)
    roles = c.get("tint_roles", {})
    pal = palette_of(profile)
    if isinstance(role, int) or (isinstance(role, str) and role.isdigit()):
        base = pal[int(role) - 1]
    elif isinstance(role, str) and role in roles:
        base = norm_hex(roles[role])
    else:
        base = norm_hex(role)
    grey = grey_of(profile)
    if base in pal or base == grey:
        return tint(base, c["tint_fraction"]), base
    # a role value that is not a palette colour (the neutral light grey) is itself the tint; its pure anchor is grey
    return base, grey if is_neutral(base) else nearest(base, pal)[0]


def nearest(h, candidates):
    """(nearest candidate, delta E)."""
    best = min(candidates, key=lambda c: delta_e(h, c))
    return best, delta_e(h, best)


# ---------------------------------------------------------------- graded bands, classes, colour maps
def _style(value):
    if isinstance(value, dict):
        return value
    from house_profile import load_profile
    default = load_profile()
    if list(value) != palette_of(default):
        raise ValueError('provide the resolved profile, not a bare custom palette')
    return default


def grades(levels, profile):
    return series_colours(_style(profile), len(levels)) if len(levels) else []


def class_colours(profile, n):
    return series_colours(_style(profile), n)


def continuous_cmap(nodes, n=256):
    """makeContinuousCmap: evenly spaced nodes, pchip in RGB -> (n, 3) float 0-255, low -> high."""
    from scipy.interpolate import PchipInterpolator
    c = np.array([h2rgb(h) for h in nodes])
    if len(c) == 1:
        return np.repeat(c, n, 0)
    if len(c) == 2:
        t = np.linspace(0, 1, n)[:, None]
        return c[0] * (1 - t) + c[1] * t
    return np.clip(PchipInterpolator(np.arange(len(c)), c)(np.linspace(0, len(c) - 1, n)), 0, 255)


def cmap_from_nodes(nodes, pos=None, n=256):
    """Piecewise-linear RGB map through nodes at positions pos (default evenly spaced) -> (n, 3) float, low -> high."""
    P = np.array([h2rgb(h) for h in nodes])
    pos = np.linspace(0, 1, len(nodes)) if pos is None else np.asarray(pos, float)
    t = np.linspace(0, 1, n)
    return np.stack([np.interp(t, pos, P[:, k]) for k in range(3)], 1)


def sample_map(cmap, t):
    """Colour(s) of an (n, 3) map at t in [0, 1]."""
    x = np.linspace(0, 1, len(cmap))
    t = np.asarray(t, float)
    return np.stack([np.interp(t, x, cmap[:, k]) for k in range(3)], -1)


def raster_cmap(profile, n=256):
    """The continuous map for rasters and continuous bands: pchip through colour.raster_palette."""
    return continuous_cmap(palette_of(profile, raster=True), n)


def end_anchors(src_rgb, palette, window=35.0, min_C=15.0):
    """Indices of the most saturated sample whose hue lies within `window` degrees of palette[0] (the 'blue' end) and
    of palette[-1] (the 'red' end) in a source map (n, 3) 0-255. Returns (i_low_colour, i_high_colour); None where the
    map has no such sample."""
    lab = rgb_to_lab(np.asarray(src_rgb, float))
    C = np.hypot(lab[:, 1], lab[:, 2])
    h = np.degrees(np.arctan2(lab[:, 2], lab[:, 1])) % 360
    out = []
    for anchor in (palette[0], palette[-1]):
        ha = lch_of(anchor)[2]
        d = np.minimum(np.abs(h - ha) % 360, 360 - np.abs(h - ha) % 360)
        ok = (d <= window) & (C >= min_C)
        out.append(int(np.argmax(np.where(ok, C, -1))) if ok.any() else None)
    return tuple(out)


# ---------------------------------------------------------------- swatch
def swatch(profile, out_png, width=1400):
    """Opaque preview: palette, raster palette, grey mixes, tints, series picks 1-8, classes, continuous map."""
    from PIL import Image, ImageDraw
    pal, rpal, grey = palette_of(profile), palette_of(profile, True), grey_of(profile)
    rows = [("palette", pal), ("raster palette", rpal),
            ("grey mixes", [grey_share(profile, s) for s in (1.0, 0.8, 0.6, 0.45, 0.3, 0.15)] + [mix_to_L(grey, 40)]),
            ("tints", [tint_role(profile, r)[0] for r in cfg(profile).get("tint_roles", {})])]
    for n in range(1, 9):
        rows.append((f"series {n}", series_colours(profile, n)))
    rows.append(("bars", sum((bar_colours(profile, n) + [WHITE] for n in (1, 2, 3)), [])))
    rows.append((f"classes {2 * len(pal) - 1}", class_colours(profile, 2 * len(pal) - 1)))
    lab_w, rh, gap = 170, 46, 6
    H = len(rows) * (rh + gap) + 2 * rh + 40
    im = Image.new("RGB", (width, H), (255, 255, 255))
    dr = ImageDraw.Draw(im)
    y = 20
    for name, cols in rows:
        dr.text((10, y + rh // 2 - 6), name, fill=(0, 0, 0))
        w = (width - lab_w - 20) / max(len(cols), 1)
        for i, c in enumerate(cols):
            x0 = lab_w + i * w
            dr.rectangle([x0, y, x0 + w - 3, y + rh], fill=tuple(int(v) for v in h2rgb(c)))
            L = lch_of(c)[0]
            dr.text((x0 + 4, y + rh - 14), c, fill=(255, 255, 255) if L < 55 else (0, 0, 0))
        y += rh + gap
    dr.text((10, y + rh // 2 - 6), "continuous map", fill=(0, 0, 0))
    cm = raster_cmap(profile, width - lab_w - 20)
    for i, c in enumerate(cm):
        dr.line([lab_w + i, y, lab_w + i, y + rh], fill=tuple(int(round(v)) for v in c))
    im.save(out_png, dpi=(144, 144))
    return out_png


# ---------------------------------------------------------------- self test
def selftest(profile):
    pal = palette_of(profile)
    res = {}
    for n in range(1, 8):
        res[f"series_{n}"] = series_colours(profile, n)
    res["lch_path_7"] = lch_path(pal, 7)
    assert res["lch_path_7"][0] == pal[0] and res["lch_path_7"][-1] == pal[-1]
    for c in pal:
        for L in (30.0, 60.0, 90.0):
            got = lch_of(mix_to_L(c, L))[0]
            assert abs(got - L) < 0.6, (c, L, got)
    res["mix_to_L_ok"] = True
    res["grey_30pct"] = grey_share(profile, 0.30)
    res["tints"] = {r: tint_role(profile, r)[0] for r in cfg(profile).get("tint_roles", {})}
    g4 = grades(["5E6EA7", "87BDCB", "FABB90", "C56E6F"], profile)
    assert g4 == series_colours(profile, 4)
    res["grades_4"] = g4
    g9 = grades(["3A4D96", "537DAE", "69ACBE", "97D3CF", "C7CFC6", "C79B7C", "F9AA74", "E4796B", "B64A4B"], profile)
    assert g9 == lch_path(pal, 9)
    res["grades_9"] = g9
    res["classes_11"] = class_colours(profile, 11)
    cm = raster_cmap(profile)
    res["cmap_ends"] = [rgb2h(cm[0]), rgb2h(cm[-1])]
    assert res["cmap_ends"] == [palette_of(profile, True)[0], palette_of(profile, True)[-1]]
    assert lch_mix("1D72B2", "C56E6F", 0.0) == "1D72B2"
    return res


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--profile", default="default")
    ap.add_argument("--series", type=int)
    ap.add_argument("--grades", nargs="+")
    ap.add_argument("--classes", type=int)
    ap.add_argument("--mix-to-L", nargs=2, metavar=("HEX", "L"))
    ap.add_argument("--swatch")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    from house_profile import load_profile
    prof = load_profile(a.profile)
    out = {}
    if a.series:
        out["series"] = series_colours(prof, a.series)
    if a.grades:
        out["grades"] = dict(zip([norm_hex(c) for c in a.grades], grades(a.grades, prof)))
    if a.classes:
        out["classes"] = class_colours(prof, a.classes)
    if a.mix_to_L:
        c = mix_to_L(a.mix_to_L[0], float(a.mix_to_L[1]))
        out["mix_to_L"] = {"colour": c, "L": round(lch_of(c)[0], 2)}
    if a.swatch:
        out["swatch"] = str(swatch(prof, a.swatch))
    if a.selftest:
        out["selftest"] = selftest(prof)
    if not out:
        out = {"palette": palette_of(prof), "raster_palette": palette_of(prof, True), "grey": grey_of(prof),
               "lch": {c: [round(v, 1) for v in lch_of(c)] for c in palette_of(prof)}}
    print(json.dumps(out, indent=1, ensure_ascii=False))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
