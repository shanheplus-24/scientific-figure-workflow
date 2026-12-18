"""House style, colour and layout helpers for the nature-figure Python backend.

Implements the bundled plotting rules (static/core/house-style.md):

- Graphik 7 pt for every text element; emphasis (including the lowercase
  7 pt panel labels) uses the real Graphik Semibold face, never Graphik Bold
  or synthetic bold. Formulas and math symbols use Latin Modern Math; verify
  that all formula glyphs exist in that font. Ordinary text may use system
  fallback for missing glyphs. Only the TrueType Regular, Italic,
  Semibold and Semibold Italic faces are registered, so any "bold" request
  resolves to Semibold.
- Axes and tick lines 0.8 pt, data lines 1.0 pt, major/minor ticks 3/1.5 pt,
  tick-label pad 3.5 pt, axis-title pad 4 pt.
- Axis ranges start and end on major ticks (round_numbers, zero margins);
  if limits are set by hand, set them to major-tick values.
- Transparent figure, axes, legend and saved-file background.
- Plot area (inside the axes frame) 4.0 x 3.6 cm.  Groups are 18 cm wide with
  at most three columns; two-column rows (2 or 4 panels) enlarge the plot area
  at the same 4.0:3.6 ratio to fill 18 cm.  A single panel keeps 4.0 x 3.6 cm
  with the figure width set by its content, or fills 18 cm on request.
- House colours: six colours 1D72B2 25819D 6BB2AD D1B47E EB9E78 C56E6F ordered
  low -> high (``ordered_colors``), blue + red for two-group contrasts, one grey
  A9ADBA for bars only (``bar_colors``), pure black for axes, ticks, error bars
  and contours, opaque 25 % tints for light fills (``tint``) and pchip ramps
  through the six colours for continuous maps (``house_cmap``).
- Default delivery: PDF only (vector, editable text).  PNG (600 dpi,
  transparent) only when the user asks for it.  When the figure goes into a
  PPT figure deck or a Word manuscript, also write a hand-off SVG with a
  physical cm size and live text to ``Validation/<date>/handoff/``.
- Super/subscripts use native mathtext formatting in Graphik, e.g.
  r"$\\mathregular{g\\ g^{-1}}$"; never Unicode superscript characters.

Usage::

    from house_layout import new_house_figure, save_house, ordered_colors
    fig, axes, layout = new_house_figure(3)
    for color, y in zip(ordered_colors(4), series):
        axes[0].plot(x, y, color=color)
    save_house(fig, "Output/figure1")             # writes figure1.pdf
    save_house(fig, "Output/figure1", handoff_svg="Validation/2026-12-10/handoff")

Run ``python house_layout.py --self-test`` to verify fonts, colours and geometry.
"""

from __future__ import annotations

import argparse
import html
import json
import math
import os
import re
import tempfile
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any, Sequence

CM_PER_INCH = 2.54
PT_PER_CM = 72.0 / CM_PER_INCH

PLOT_W_CM = 4.0
PLOT_H_CM = 3.6
GROUP_WIDTH_CM = 18.0
MAX_COLS = 3

# Outer margins and gutters (cm): room for tick labels, axis titles and panel labels.
LEFT_CM = 1.3
RIGHT_CM = 0.4
TOP_CM = 0.5
BOTTOM_CM = 1.0
ROW_GAP_CM = 1.4
TWO_COL_GAP_CM = 2.0

# Panel label offset from the axes top-left corner, in points.
PANEL_LABEL_OFFSET_PT = (-26.0, 4.0)

# ---------------------------------------------------------------------------
# Fonts
# ---------------------------------------------------------------------------

FONT_FAMILY = "Graphik"
SEMIBOLD_FAMILY = "Graphik Semibold"   # face name used in hand-off SVG text
MATH_FAMILY = "Latin Modern Math"
_FONT_ROOT = Path(os.environ.get('WINDIR', 'C:/Windows')) / 'Fonts'


def _local_fonts():
    # Local settings live beside the skills tree. Do not evaluate shell scripts.
    if os.environ.get('NATURE_FIGURE_GRAPHIK_DIR') and os.environ.get('NATURE_FIGURE_MATH_FONT'):
        return {}
    config = Path(__file__).resolve().parents[3] / 'skill-profiles' / 'scientific-figure-workflow' / 'fonts.json'
    if not config.is_file():
        return {}
    data = json.loads(config.read_text(encoding='utf-8-sig'))
    if not isinstance(data, dict) or any(key not in ('graphik_dir', 'math_font') or
            not isinstance(value, str) or not Path(value).is_absolute() for key, value in data.items()):
        raise ValueError(f'Expected absolute graphik_dir and/or math_font paths in {config}')
    return data


_fonts = _local_fonts()
GRAPHIK_DIR = Path(os.environ.get('NATURE_FIGURE_GRAPHIK_DIR') or _fonts.get('graphik_dir', _FONT_ROOT))
MATH_FONT_FILE = Path(os.environ.get('NATURE_FIGURE_MATH_FONT') or _fonts.get('math_font', _FONT_ROOT / 'latinmodern-math.ttf'))
# Regular, Italic, Semibold, Semibold Italic only: no Bold/Medium/Light faces.
GRAPHIK_FILES = (
    "Graphik-Regular.ttf",
    "Graphik-RegularItalic.ttf",
    "Graphik-Semibold.ttf",
    "Graphik-SemiboldItalic-2023.ttf",
)
HOUSE_FONT_WEIGHTS = (400, 600)

# ---------------------------------------------------------------------------
# Colours
# ---------------------------------------------------------------------------

# Six house colours, ordered from low to high value.
HOUSE_COLORS = ("#1D72B2", "#25819D", "#6BB2AD", "#D1B47E", "#EB9E78", "#C56E6F")
HOUSE_BLUE = HOUSE_COLORS[0]
HOUSE_RED = HOUSE_COLORS[-1]
HOUSE_GREY = "#A9ADBA"      # the only grey; bars only
HOUSE_BLACK = "#000000"     # axes, ticks, error bars, contours
HOUSE_WHITE = "#FFFFFF"
BITMAP_LIGHT_CYAN = "#B0DEDA"
# Bitmap colour bands (imshow images, recoloured rasters) keep a light middle.
BITMAP_RAMP_NODES = HOUSE_COLORS[:2] + (BITMAP_LIGHT_CYAN,) + HOUSE_COLORS[3:]
# Evenly spaced picks (1-based) for ordered series of up to six members.
ORDERED_PICKS = {
    1: (1,),
    2: (1, 6),
    3: (1, 3, 6),
    4: (1, 3, 4, 6),
    5: (1, 2, 3, 5, 6),
    6: (1, 2, 3, 4, 5, 6),
}
TINT_FRACTION = 0.25
# Error bars in pure black at the axis line width; pass as **ERRORBAR_KW.
ERRORBAR_KW = {"ecolor": HOUSE_BLACK, "elinewidth": 0.8, "capthick": 0.8}

HOUSE_RCPARAMS: dict[str, Any] = {
    # Plain-text fallback: glyphs missing in Graphik (e.g. U+2225, U+22A5) are
    # drawn from Latin Modern Math.
    "font.family": [FONT_FAMILY, MATH_FAMILY],
    "font.weight": "normal",
    "font.size": 7,
    "axes.labelsize": 7,
    "axes.titlesize": 7,
    "axes.titleweight": "normal",
    "xtick.labelsize": 7,
    "ytick.labelsize": 7,
    "legend.fontsize": 7,
    "legend.title_fontsize": 7,
    "figure.titlesize": 7,
    "figure.titleweight": "normal",
    "mathtext.fontset": "custom",
    "mathtext.rm": FONT_FAMILY,
    "mathtext.it": f"{FONT_FAMILY}:italic",
    "mathtext.bf": f"{FONT_FAMILY}:semibold",
    "mathtext.bfit": f"{FONT_FAMILY}:italic:semibold",
    "mathtext.sf": FONT_FAMILY,
    "mathtext.default": "regular",
    "text.color": HOUSE_BLACK,
    "axes.edgecolor": HOUSE_BLACK,
    "axes.labelcolor": HOUSE_BLACK,
    "xtick.color": HOUSE_BLACK,
    "ytick.color": HOUSE_BLACK,
    "xtick.labelcolor": HOUSE_BLACK,
    "ytick.labelcolor": HOUSE_BLACK,
    "axes.linewidth": 0.8,
    "xtick.major.width": 0.8,
    "ytick.major.width": 0.8,
    "xtick.minor.width": 0.8,
    "ytick.minor.width": 0.8,
    "xtick.major.size": 3.0,
    "ytick.major.size": 3.0,
    "xtick.minor.size": 1.5,
    "ytick.minor.size": 1.5,
    "xtick.major.pad": 3.5,
    "ytick.major.pad": 3.5,
    "xtick.minor.pad": 3.5,
    "ytick.minor.pad": 3.5,
    "axes.labelpad": 4.0,
    # Axis ranges start and end on major ticks at the frame corners, no padding.
    "axes.autolimit_mode": "round_numbers",
    "axes.xmargin": 0.0,
    "axes.ymargin": 0.0,
    "lines.linewidth": 1.0,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "legend.frameon": False,
    "figure.facecolor": "none",
    "axes.facecolor": "none",
    "savefig.facecolor": "none",
    "savefig.transparent": True,
    "savefig.dpi": 600,
    "svg.fonttype": "none",
    "pdf.fonttype": 42,
}


def _hex_to_rgb01(color: str) -> tuple[float, float, float]:
    value = color.strip().lstrip("#")
    if len(value) != 6:
        raise ValueError(f"expected a #RRGGBB colour, got {color!r}")
    return tuple(int(value[i : i + 2], 16) / 255.0 for i in (0, 2, 4))  # type: ignore[return-value]


def _rgb01_to_hex(rgb: Sequence[float]) -> str:
    return "#" + "".join(f"{round(min(1.0, max(0.0, channel)) * 255):02X}" for channel in rgb)


def _srgb_to_linear(c: float) -> float:
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def _linear_to_srgb(c: float) -> float:
    c = min(1.0, max(0.0, c))
    return 12.92 * c if c <= 0.0031308 else 1.055 * c ** (1 / 2.4) - 0.055


_RGB_TO_XYZ = ((0.4124564, 0.3575761, 0.1804375), (0.2126729, 0.7151522, 0.0721750), (0.0193339, 0.1191920, 0.9503041))
_XYZ_TO_RGB = ((3.2404542, -1.5371385, -0.4985314), (-0.9692660, 1.8760108, 0.0415560), (0.0556434, -0.2040259, 1.0572252))
_WHITE_D65 = (0.95047, 1.0, 1.08883)
_LAB_DELTA = 6.0 / 29.0


def hex_to_lch(color: str) -> tuple[float, float, float]:
    """CIE LCh(ab), D65, for an sRGB hex colour."""
    linear = [_srgb_to_linear(c) for c in _hex_to_rgb01(color)]
    xyz = [sum(_RGB_TO_XYZ[i][j] * linear[j] for j in range(3)) / _WHITE_D65[i] for i in range(3)]
    f = [t ** (1 / 3) if t > _LAB_DELTA**3 else t / (3 * _LAB_DELTA**2) + 4 / 29 for t in xyz]
    lightness, a, b = 116 * f[1] - 16, 500 * (f[0] - f[1]), 200 * (f[1] - f[2])
    return lightness, math.hypot(a, b), math.degrees(math.atan2(b, a)) % 360


def lch_to_hex(lightness: float, chroma: float, hue_deg: float) -> str:
    a = chroma * math.cos(math.radians(hue_deg))
    b = chroma * math.sin(math.radians(hue_deg))
    fy = (lightness + 16) / 116
    f = (fy + a / 500, fy, fy - b / 200)
    xyz = [(t**3 if t > _LAB_DELTA else 3 * _LAB_DELTA**2 * (t - 4 / 29)) * _WHITE_D65[i] for i, t in enumerate(f)]
    linear = [sum(_XYZ_TO_RGB[i][j] * xyz[j] for j in range(3)) for i in range(3)]
    return _rgb01_to_hex([_linear_to_srgb(c) for c in linear])


def lch_mix(color_a: str, color_b: str, fraction: float) -> str:
    """Interpolate in CIE LCh; the hue takes the short arc."""
    l1, c1, h1 = hex_to_lch(color_a)
    l2, c2, h2 = hex_to_lch(color_b)
    dh = (h2 - h1 + 180) % 360 - 180
    return lch_to_hex(l1 + (l2 - l1) * fraction, c1 + (c2 - c1) * fraction, h1 + dh * fraction)


def _lch_path(position: float, nodes: Sequence[str] = HOUSE_COLORS) -> str:
    """Colour at ``position`` in [0, 1] along equally spaced LCh nodes."""
    scaled = min(1.0, max(0.0, position)) * (len(nodes) - 1)
    index = min(int(math.floor(scaled)), len(nodes) - 2)
    local = scaled - index
    if local < 1e-12:
        return nodes[index].upper()
    if local > 1 - 1e-12:
        return nodes[index + 1].upper()
    return lch_mix(nodes[index], nodes[index + 1], local)


def ordered_colors(n: int) -> list[str]:
    """Colours for ``n`` ordered series, lowest value first.

    Up to six series take evenly spaced house colours (2: 1, 6; 3: 1, 3, 6;
    4: 1, 3, 4, 6; 5: 1, 2, 3, 5, 6; 6: 1-6).  More than six are sampled at
    equal steps along the six colours in CIE LCh (short hue arc); no other
    colours are added and no single-hue lightness steps are used.  Unordered
    categories take the same picks in legend order.
    """
    if n < 1:
        raise ValueError("n must be at least 1")
    if n in ORDERED_PICKS:
        return [HOUSE_COLORS[i - 1] for i in ORDERED_PICKS[n]]
    return [_lch_path(i / (n - 1)) for i in range(n)]


def contrast_pair() -> tuple[str, str]:
    """Two-group comparison: blue + red."""
    return HOUSE_BLUE, HOUSE_RED


def bar_colors(n_groups: int, *, ordered: bool = False) -> list[str]:
    """Bar fills: 1 group blue; 2 blue + red; 3 blue + grey + red.

    More than three bar groups have no fixed house rule: pass ``ordered=True``
    for ordered groups (``ordered_colors``) or ask the user.
    """
    table = {1: [HOUSE_BLUE], 2: [HOUSE_BLUE, HOUSE_RED], 3: [HOUSE_BLUE, HOUSE_GREY, HOUSE_RED]}
    if n_groups in table:
        return list(table[n_groups])
    if ordered:
        return ordered_colors(n_groups)
    raise ValueError("more than three bar groups: pass ordered=True for ordered groups or ask the user")


def tint(color: str, fraction: float = TINT_FRACTION) -> str:
    """Opaque light fill: ``fraction`` of ``color`` premixed with white (default 25 %)."""
    if not 0 <= fraction <= 1:
        raise ValueError("fraction must lie in [0, 1]")
    rgb = _hex_to_rgb01(color)
    return _rgb01_to_hex([fraction * c + (1 - fraction) for c in rgb])


def _pchip_slopes(x: Sequence[float], y: Sequence[float]) -> list[float]:
    """Shape-preserving piecewise cubic Hermite slopes (Fritsch-Carlson, as MATLAB/SciPy pchip)."""
    n = len(x)
    h = [x[k + 1] - x[k] for k in range(n - 1)]
    delta = [(y[k + 1] - y[k]) / h[k] for k in range(n - 1)]
    d = [0.0] * n
    for k in range(1, n - 1):
        if delta[k - 1] * delta[k] > 0:
            w1 = 2 * h[k] + h[k - 1]
            w2 = h[k] + 2 * h[k - 1]
            d[k] = (w1 + w2) / (w1 / delta[k - 1] + w2 / delta[k])

    def end_slope(h0: float, h1: float, d0: float, d1: float) -> float:
        slope = ((2 * h0 + h1) * d0 - h0 * d1) / (h0 + h1)
        if slope * d0 <= 0:
            return 0.0
        if d0 * d1 < 0 and abs(slope) > abs(3 * d0):
            return 3 * d0
        return slope

    if n == 2:
        d[0] = d[1] = delta[0]
    else:
        d[0] = end_slope(h[0], h[1], delta[0], delta[1])
        d[-1] = end_slope(h[-1], h[-2], delta[-1], delta[-2])
    return d


def _pchip_eval(x: Sequence[float], y: Sequence[float], d: Sequence[float], t: float) -> float:
    k = max(0, min(len(x) - 2, next((i for i in range(len(x) - 1) if t <= x[i + 1]), len(x) - 2)))
    h = x[k + 1] - x[k]
    s = (t - x[k]) / h
    h00 = (1 + 2 * s) * (1 - s) ** 2
    h10 = s * (1 - s) ** 2
    h01 = s * s * (3 - 2 * s)
    h11 = s * s * (s - 1)
    return h00 * y[k] + h10 * h * d[k] + h01 * y[k + 1] + h11 * h * d[k + 1]


def ramp_colors(n: int = 256, *, bitmap: bool = False) -> list[str]:
    """``n`` samples of the continuous house ramp (RGB pchip through equally spaced nodes).

    ``bitmap=True`` uses light cyan B0DEDA as the third node, for bitmap colour
    bands (imshow images, recoloured rasters, image-type colour bars).
    """
    if n < 2:
        raise ValueError("n must be at least 2")
    nodes = BITMAP_RAMP_NODES if bitmap else HOUSE_COLORS
    x = [i / (len(nodes) - 1) for i in range(len(nodes))]
    channels = list(zip(*(_hex_to_rgb01(c) for c in nodes)))
    slopes = [_pchip_slopes(x, channel) for channel in channels]
    samples = []
    for i in range(n):
        t = i / (n - 1)
        samples.append(_rgb01_to_hex([_pchip_eval(x, channel, slope, t) for channel, slope in zip(channels, slopes)]))
    return samples


def house_cmap(*, bitmap: bool = False, n: int = 256, reverse: bool = False) -> Any:
    """Matplotlib colormap of the house ramp, low value = blue, high value = red.

    Temperature always maps low to blue and high to red.
    """
    from matplotlib.colors import ListedColormap

    colors = ramp_colors(n, bitmap=bitmap)
    name = "house_bitmap" if bitmap else "house"
    if reverse:
        colors, name = colors[::-1], name + "_r"
    return ListedColormap(colors, name=name)


def register_house_colormaps() -> None:
    """Register 'house', 'house_bitmap' and their '_r' versions once."""
    import matplotlib as mpl

    for bitmap in (False, True):
        for reverse in (False, True):
            cmap = house_cmap(bitmap=bitmap, reverse=reverse)
            if cmap.name not in mpl.colormaps:
                mpl.colormaps.register(cmap, name=cmap.name)


def register_house_fonts(*, strict: bool = True) -> dict[str, str]:
    """Register the Graphik TrueType faces and Latin Modern Math with matplotlib.

    Graphik entries with other weights (Bold, Medium, Light), for example from
    a system font scan, are removed from the matplotlib font list so that no
    text can resolve to Graphik Bold.
    """
    from matplotlib import font_manager

    registered: dict[str, str] = {}
    missing: list[str] = []
    known = {os.path.normcase(os.path.abspath(entry.fname)) for entry in font_manager.fontManager.ttflist}
    for path in [GRAPHIK_DIR / name for name in GRAPHIK_FILES] + [MATH_FONT_FILE]:
        if path.is_file():
            if os.path.normcase(os.path.abspath(path)) not in known:
                font_manager.fontManager.addfont(str(path))
            registered[path.name] = str(path)
        else:
            missing.append(str(path))
    # Restrict the family to the selected files, including aliases from the OS cache.
    allowed = {os.path.normcase(os.path.abspath(path)) for path in registered.values()}
    font_manager.fontManager.ttflist = [
        entry for entry in font_manager.fontManager.ttflist
        if not entry.name.casefold().startswith("graphik")
        or os.path.normcase(os.path.abspath(entry.fname)) in allowed
    ]
    cached = getattr(font_manager.fontManager, "_findfont_cached", None)
    if cached is not None and hasattr(cached, "cache_clear"):
        cached.cache_clear()
    if strict and missing:
        raise FileNotFoundError(
            "Check NATURE_FIGURE_GRAPHIK_DIR and NATURE_FIGURE_MATH_FONT. Missing: " + "; ".join(missing)
        )
    return registered


def apply_house_style() -> None:
    import matplotlib as mpl

    register_house_fonts()
    register_house_colormaps()
    mpl.rcParams.update(HOUSE_RCPARAMS)
    mpl.rcParams["axes.prop_cycle"] = mpl.cycler(color=list(HOUSE_COLORS))
    mpl.rcParams["image.cmap"] = "house"


def grid_shape(n_panels: int) -> tuple[int, int]:
    """Rows/columns: 1 -> 1x1, 2 -> 1x2, 4 -> 2x2, otherwise at most 3 per row."""
    if n_panels < 1:
        raise ValueError("n_panels must be at least 1")
    if n_panels == 1:
        return 1, 1
    ncols = 2 if n_panels in (2, 4) else MAX_COLS
    return math.ceil(n_panels / ncols), ncols


@dataclass(frozen=True)
class HouseLayout:
    n_panels: int
    nrows: int
    ncols: int
    plot_w_cm: float
    plot_h_cm: float
    col_gap_cm: float
    fig_w_cm: float
    fig_h_cm: float

    def gridspec_kwargs(self) -> dict[str, float]:
        """Figure-fraction GridSpec parameters that give the exact plot areas."""
        return {
            "left": LEFT_CM / self.fig_w_cm,
            "right": 1 - RIGHT_CM / self.fig_w_cm,
            "bottom": BOTTOM_CM / self.fig_h_cm,
            "top": 1 - TOP_CM / self.fig_h_cm,
            "wspace": self.col_gap_cm / self.plot_w_cm,
            "hspace": ROW_GAP_CM / self.plot_h_cm,
        }


def compute_layout(n_panels: int, *, fill_width: bool = False) -> HouseLayout:
    nrows, ncols = grid_shape(n_panels)
    if ncols == 1:
        if fill_width:
            plot_w = GROUP_WIDTH_CM - LEFT_CM - RIGHT_CM
            plot_h = plot_w * PLOT_H_CM / PLOT_W_CM
            fig_w = GROUP_WIDTH_CM
        else:
            plot_w, plot_h = PLOT_W_CM, PLOT_H_CM
            fig_w = LEFT_CM + plot_w + RIGHT_CM
        gap = 0.0
    elif ncols == 2:
        gap = TWO_COL_GAP_CM
        plot_w = (GROUP_WIDTH_CM - LEFT_CM - RIGHT_CM - gap) / 2
        plot_h = plot_w * PLOT_H_CM / PLOT_W_CM
        fig_w = GROUP_WIDTH_CM
    else:
        plot_w, plot_h = PLOT_W_CM, PLOT_H_CM
        gap = (GROUP_WIDTH_CM - LEFT_CM - RIGHT_CM - ncols * plot_w) / (ncols - 1)
        fig_w = GROUP_WIDTH_CM
    fig_h = TOP_CM + nrows * plot_h + (nrows - 1) * ROW_GAP_CM + BOTTOM_CM
    return HouseLayout(n_panels, nrows, ncols, plot_w, plot_h, gap, fig_w, fig_h)


def add_panel_label(ax: Any, label: str) -> Any:
    """Lowercase 7 pt Graphik Semibold label at a fixed point offset from the axes top-left."""
    return ax.annotate(
        label,
        xy=(0, 1),
        xycoords="axes fraction",
        xytext=PANEL_LABEL_OFFSET_PT,
        textcoords="offset points",
        fontsize=7,
        fontfamily=FONT_FAMILY,
        fontweight="semibold",
        ha="left",
        va="bottom",
    )


def new_house_figure(
    n_panels: int,
    *,
    fill_width: bool = False,
    panel_labels: bool = True,
) -> tuple[Any, list[Any], HouseLayout]:
    """Create a figure whose plot areas follow the house layout exactly."""
    import matplotlib.pyplot as plt

    apply_house_style()
    layout = compute_layout(n_panels, fill_width=fill_width)
    fig = plt.figure(figsize=(layout.fig_w_cm / CM_PER_INCH, layout.fig_h_cm / CM_PER_INCH))
    grid = fig.add_gridspec(layout.nrows, layout.ncols, **layout.gridspec_kwargs())
    axes = []
    for index in range(n_panels):
        row, col = divmod(index, layout.ncols)
        ax = fig.add_subplot(grid[row, col])
        if panel_labels and n_panels > 1:
            add_panel_label(ax, chr(ord("a") + index))
        axes.append(ax)
    return fig, axes, layout


def handoff_dir(project_root: str | Path, day: str | None = None) -> Path:
    """``<project>/Validation/<YYYY-MM-DD>/handoff`` for hand-off SVGs."""
    return Path(project_root) / "Validation" / (day or date.today().isoformat()) / "handoff"


_SVG_ROOT = re.compile(r"<svg\b[^>]*>", re.S)
_SVG_LENGTH = re.compile(r'\b(width|height)="([0-9.]+)(pt|px)?"')
_STYLE_ATTR = re.compile(r'style="([^"]*)"')
_PLAIN_TEXT = re.compile(r"(<text\b[^>]*>)([^<]*)(</text>)")
_graphik_charmap: set[int] | None = None


def _graphik_codepoints() -> set[int]:
    global _graphik_charmap
    if _graphik_charmap is None:
        from matplotlib.ft2font import FT2Font

        _graphik_charmap = set(FT2Font(str(GRAPHIK_DIR / "Graphik-Regular.ttf")).get_charmap())
    return _graphik_charmap


def _parse_style(style: str) -> list[list[str]]:
    items = []
    for part in style.split(";"):
        if ":" in part:
            key, value = part.split(":", 1)
            items.append([key.strip(), value.strip()])
    return items


def _format_style(items: list[list[str]]) -> str:
    return "; ".join(f"{key}: {value}" for key, value in items)


def _normalise_style(style: str) -> str:
    """Graphik weight 600 -> the 'Graphik Semibold' face; drop the math fallback family."""
    items = _parse_style(style)
    keys = {key: value for key, value in items}
    family = keys.get("font-family", "")
    if FONT_FAMILY.lower() not in family.lower():
        return style
    weight = keys.get("font-weight", "").lower()
    new_items = []
    for key, value in items:
        if key == "font-weight" and weight in {"600", "semibold", "demibold"}:
            continue
        if key == "font-family":
            value = f"'{SEMIBOLD_FAMILY}'" if weight in {"600", "semibold", "demibold"} else f"'{FONT_FAMILY}'"
        new_items.append([key, value])
    return _format_style(new_items)


def _split_fallback_runs(match: re.Match[str]) -> str:
    """Wrap characters Graphik lacks in a Latin Modern Math tspan."""
    start, content, end = match.groups()
    if MATH_FAMILY not in start:
        return match.group(0)
    covered = _graphik_codepoints()
    text = html.unescape(content)
    runs: list[tuple[bool, str]] = []
    for char in text:
        ok = char.isspace() or ord(char) in covered
        if runs and runs[-1][0] == ok:
            runs[-1] = (ok, runs[-1][1] + char)
        else:
            runs.append((ok, char))
    body = "".join(
        html.escape(chunk, quote=False) if ok else f"<tspan style=\"font-family: '{MATH_FAMILY}'\">{html.escape(chunk, quote=False)}</tspan>"
        for ok, chunk in runs
    )
    return start + body + end


def finalize_handoff_svg(path: str | Path) -> Path:
    """Give the SVG root a physical size in cm and name the real Graphik faces.

    - width/height in pt (or px at 72 dpi) become cm; the viewBox is kept;
    - text keeps live ``<text>`` elements; characters Graphik lacks get an
      explicit Latin Modern Math run, every other run is plain 'Graphik';
    - Graphik weight 600 becomes the 'Graphik Semibold' face (no synthetic bold).
    """
    path = Path(path)
    text = path.read_text(encoding="utf-8")
    root = _SVG_ROOT.search(text)
    if root is None:
        raise ValueError(f"no <svg> root element in {path}")

    def to_cm(match: re.Match[str]) -> str:
        value = float(match.group(2))
        unit = match.group(3) or "px"
        points = value if unit == "pt" else value * 72.0 / 96.0
        return f'{match.group(1)}="{points / PT_PER_CM:.4f}cm"'

    new_root = _SVG_LENGTH.sub(to_cm, root.group(0))
    text = text[: root.start()] + new_root + text[root.end() :]
    text = _PLAIN_TEXT.sub(_split_fallback_runs, text)
    text = _STYLE_ATTR.sub(lambda m: f'style="{_normalise_style(m.group(1))}"', text)
    path.write_text(text, encoding="utf-8", newline="\n")
    return path


def save_house(
    fig: Any,
    prefix: str | Path,
    *,
    png: bool = False,
    handoff_svg: str | Path | None = None,
    dpi: int = 600,
) -> dict[str, str]:
    """Write the default deliverable (PDF) and, on request, PNG and a hand-off SVG.

    - PDF always: vector, editable TrueType text (``pdf.fonttype = 42``).
    - ``png=True`` only when the user asked for PNG: 600 dpi, transparent.
    - ``handoff_svg``: a directory (normally ``handoff_dir(project)``) or a
      ``.svg`` path, for figures that go into a PPT deck or Word manuscript.
      Root size in cm, live text (``svg.fonttype = "none"``); it is a
      Validation file, not an extra deliverable.

    The figure size is kept exactly (no ``bbox_inches="tight"``).  Tool
    attribution metadata is removed per the global delivery rules.
    """
    import matplotlib as mpl

    prefix = Path(prefix)
    if prefix.suffix.lower() in {".png", ".pdf", ".svg", ".tif", ".tiff"}:
        prefix = prefix.with_suffix("")
    prefix.parent.mkdir(parents=True, exist_ok=True)
    paths = {"pdf": str(prefix.with_suffix(".pdf"))}
    with mpl.rc_context({"pdf.fonttype": 42, "svg.fonttype": "none"}):
        fig.savefig(paths["pdf"], transparent=True, metadata={"Creator": None, "Producer": None})
        if png:
            paths["png"] = str(prefix.with_suffix(".png"))
            fig.savefig(paths["png"], dpi=dpi, transparent=True, metadata={"Software": None})
        if handoff_svg is not None:
            target = Path(handoff_svg)
            if target.suffix.lower() != ".svg":
                target = target / f"{prefix.name}.svg"
            target.parent.mkdir(parents=True, exist_ok=True)
            fig.savefig(target, transparent=True, metadata={"Creator": None})
            finalize_handoff_svg(target)
            paths["handoff_svg"] = str(target)
    return paths


def measured_plot_areas_cm(fig: Any, axes: list[Any]) -> list[tuple[float, float]]:
    fig.canvas.draw()
    width_in, height_in = fig.get_size_inches()
    sizes = []
    for ax in axes:
        box = ax.get_position()
        sizes.append((box.width * width_in * CM_PER_INCH, box.height * height_in * CM_PER_INCH))
    return sizes


def run_self_tests() -> None:
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager

    # Colours.
    assert ordered_colors(2) == ["#1D72B2", "#C56E6F"]
    assert ordered_colors(3) == ["#1D72B2", "#6BB2AD", "#C56E6F"]
    assert ordered_colors(4) == ["#1D72B2", "#6BB2AD", "#D1B47E", "#C56E6F"]
    assert ordered_colors(5) == ["#1D72B2", "#25819D", "#6BB2AD", "#EB9E78", "#C56E6F"]
    assert ordered_colors(6) == list(HOUSE_COLORS)
    nine = ordered_colors(9)
    assert len(nine) == len(set(nine)) == 9 and nine[0] == HOUSE_BLUE and nine[-1] == HOUSE_RED
    # LCh midpoints agreed with the user on 2026-12-07.
    for a, b, mid in (("#25819D", "#6BB2AD", "#459AA6"), ("#6BB2AD", "#D1B47E", "#95B88C"), ("#EB9E78", "#C56E6F", "#DA8573")):
        assert lch_mix(a, b, 0.5) == mid, (a, b, lch_mix(a, b, 0.5))
    assert bar_colors(1) == [HOUSE_BLUE]
    assert bar_colors(2) == [HOUSE_BLUE, HOUSE_RED]
    assert bar_colors(3) == [HOUSE_BLUE, HOUSE_GREY, HOUSE_RED]
    assert contrast_pair() == (HOUSE_BLUE, HOUSE_RED)
    assert tint(HOUSE_GREY, 0.30) == "#E5E6EA"
    ramp = ramp_colors(6)
    assert ramp == list(HOUSE_COLORS), ramp
    bitmap = ramp_colors(6, bitmap=True)
    assert bitmap[2] == BITMAP_LIGHT_CYAN and bitmap[0] == HOUSE_BLUE and bitmap[-1] == HOUSE_RED, bitmap
    try:
        from scipy.interpolate import PchipInterpolator
    except ImportError:
        pass
    else:
        xs = [i / 5 for i in range(6)]
        channels = list(zip(*(_hex_to_rgb01(c) for c in HOUSE_COLORS)))
        for channel in channels:
            ref = PchipInterpolator(xs, channel)
            slopes = _pchip_slopes(xs, channel)
            for t in (0.03, 0.31, 0.5, 0.77, 0.99):
                assert abs(float(ref(t)) - _pchip_eval(xs, channel, slopes, t)) < 1e-12

    # Fonts: Graphik Regular for text, the real Semibold face for emphasis.
    register_house_fonts()
    regular = font_manager.findfont(font_manager.FontProperties(family=FONT_FAMILY), fallback_to_default=False)
    semibold = font_manager.findfont(
        font_manager.FontProperties(family=FONT_FAMILY, weight="semibold"), fallback_to_default=False
    )
    bold = font_manager.findfont(font_manager.FontProperties(family=FONT_FAMILY, weight="bold"), fallback_to_default=False)
    assert Path(regular).name == "Graphik-Regular.ttf", regular
    assert Path(semibold).name == "Graphik-Semibold.ttf", semibold
    assert Path(bold).name == "Graphik-Semibold.ttf", bold

    expected_shapes = {1: (1, 1), 2: (1, 2), 3: (1, 3), 4: (2, 2), 5: (2, 3), 6: (2, 3), 7: (3, 3)}
    for n, shape in expected_shapes.items():
        assert grid_shape(n) == shape, (n, grid_shape(n))

    for n in range(1, 8):
        for fill in (False, True):
            fig, axes, layout = new_house_figure(n, fill_width=fill)
            sizes = measured_plot_areas_cm(fig, axes)
            for w, h in sizes:
                assert abs(w - layout.plot_w_cm) < 1e-6 and abs(h - layout.plot_h_cm) < 1e-6, (n, w, h)
                assert abs(h / w - PLOT_H_CM / PLOT_W_CM) < 1e-9
            if layout.ncols == 3 or (layout.ncols == 1 and not fill):
                assert abs(layout.plot_w_cm - 4.0) < 1e-9 and abs(layout.plot_h_cm - 3.6) < 1e-9
            if layout.ncols > 1 or fill:
                assert abs(fig.get_size_inches()[0] * CM_PER_INCH - GROUP_WIDTH_CM) < 1e-9
            plt.close(fig)

    # Axis ranges must start and end on major ticks.
    fig, axes, _ = new_house_figure(1)
    axes[0].plot([0.3, 9.7], [-1.83, 1.21])
    fig.canvas.draw()
    for lim, ticks in ((axes[0].get_xlim(), axes[0].get_xticks()), (axes[0].get_ylim(), axes[0].get_yticks())):
        assert any(abs(lim[0] - t) < 1e-9 for t in ticks) and any(abs(lim[1] - t) < 1e-9 for t in ticks), (lim, ticks)

    # Default export is PDF only; the hand-off SVG has a cm root and live text.
    with tempfile.TemporaryDirectory() as tmp:
        axes[0].set_xlabel("Angle \u2225 axis")
        paths = save_house(fig, Path(tmp) / "fig", handoff_svg=Path(tmp) / "handoff")
        assert set(paths) == {"pdf", "handoff_svg"} and Path(paths["pdf"]).is_file()
        assert not (Path(tmp) / "fig.png").exists()
        svg = Path(paths["handoff_svg"]).read_text(encoding="utf-8")
        root = _SVG_ROOT.search(svg).group(0)
        assert re.search(r'width="[0-9.]+cm"', root) and re.search(r'height="[0-9.]+cm"', root), root
        assert "<text" in svg and f"font-family: '{MATH_FAMILY}'" in svg
    plt.close(fig)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--self-test", action="store_true")
    parser.add_argument("--describe", type=int, metavar="N", help="print the layout for N panels")
    parser.add_argument("--colors", type=int, metavar="N", help="print ordered house colours for N series")
    args = parser.parse_args()
    if args.self_test:
        run_self_tests()
        print("house_layout.py self-test: PASS")
    if args.describe:
        print(compute_layout(args.describe))
    if args.colors:
        print(" ".join(ordered_colors(args.colors)))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
