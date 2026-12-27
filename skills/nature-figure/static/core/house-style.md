<!-- Adapted for scientific-figure-workflow (style and documentation). -->
# User house style (overrides every other default in this skill)

These rules ship with the skill. They override the
typography, line widths, dimensions, background and export defaults found
anywhere else in this skill (fragments, references, templates, examples and
journal notes). Apply them unless the current user request says otherwise. If a
target journal's requirement conflicts with them, report the conflict and let
the user decide.

## Style

| Item | Rule |
| --- | --- |
| Text | Every text element (title, axis titles, ticks, legend, annotations, data labels, panel labels) is **Graphik 7 pt** at final physical size, set explicitly; emphasis uses the real Graphik Semibold face, not Bold or synthetic bold. Formulae and mathematical symbols use Latin Modern Math; check glyph coverage |
| Panel labels | Graphik Semibold lowercase `a`, `b`, `c`, 7 pt, at the panel's top-left corner |
| Lines | Axes and tick lines 0.8 pt; data lines 1.0 pt |
| Ticks | Major 3 pt, minor 1.5 pt; tick-label pad 3.5 pt; axis-title pad 4 pt |
| Axis range | X and Y ranges start and end on major ticks, so the first and last ticks sit at the frame corners with no padding. When a legend or data needs room, extend to the next major tick, never by arbitrary margins. Python: `axes.autolimit_mode = "round_numbers"` with zero margins (in `house_layout.HOUSE_RCPARAMS`); manual limits must be tick values |
| Background | Figure, axes, legend and text-box backgrounds transparent; PNG saved with a transparent background. Keep scientific fills (bars, heatmaps, uncertainty bands) |

## Colour

Use the ordered six-colour palette `1D72B2 25819D 6BB2AD D1B47E EB9E78 C56E6F`. For 2, 3, 4, 5 and 6 ordered series select respectively indices 1,6; 1,3,6; 1,3,4,6; 1,2,3,5,6; and 1–6. For more than six interpolate in CIE LCh with shortest-arc hue; two-group comparisons use blue and red. Keep each object the same colour across panels. Grey `A9ADBA` is reserved for bars: one group blue, two blue/red, three blue/grey/red. Axes, ticks, error bars and contours are black; near-black (CIELAB L < 30) is black. Default to opaque pure colours, no shadows or glow; the sole light tint is 25% colour premixed with 75% white. Continuous colour maps use pchip through the six nodes, with `B0DEDA` as the third node for bitmap colour bands; temperature is low blue, high red. User or mandatory journal requirements override the palette.

## Plot area and layout

The **plot area** is the inside of the axes frame. Tick labels, axis titles,
legends and panel labels are outside it.

| Case | Figure width | Each plot area |
| --- | --- | --- |
| Single panel | By content | 4.0 × 3.6 cm; on request, enlarge at 4.0:3.6 to fill 18 cm |
| Three per row (3 panels; 5–6 as 3×2; and so on) | 18 cm | 4.0 × 3.6 cm |
| Two per row (2 panels as 1×2; 4 as 2×2) | 18 cm | 4.0 × 3.6 cm in the first two columns of the three-column grid; not enlarged. The third column stays empty or holds the legend |

- At most three panels per row; a short last row aligns with the columns above.
- Resolve crowding by moving margins and panels, never by shrinking text or
  scaling the whole figure.
- This fixed grid replaces the "hero panel with unequal subplots" default in
  `stance.md` unless the user asks for an asymmetric layout.
- Python: use `scripts/house_layout.py` (`new_house_figure`, `save_house`). It
  builds the exact plot areas with a GridSpec, so the alignment audit infers
  rows and columns automatically. R: see the house theme in
  `static/fragments/backend/r.md`.

## Units, super- and subscripts

- Units as products and powers with spaces, e.g. `g g-1`, `mol kg-1`, where the
  plain characters `-1` are formatted as superscript. Do not switch to `g/g`.
- Chemical formulas and variables likewise: the `2` in `MgCl2` and the `f` in
  `cf` are formatted as subscripts.
- Use the plotting software's native super/subscript formatting (the same idea
  as PowerPoint's Ctrl+Shift+= / Ctrl+=). Their size and baseline shift follow
  the software's default ratio; **scripts are exempt from any minimum glyph-size
  floor** and are not enlarged to 7 pt.
  - matplotlib: mathtext with Graphik for ordinary characters (set by `house_layout.HOUSE_RCPARAMS`), e.g.
    `r"$\mathregular{g\ g^{-1}}$"`.
  - R: plotmath, e.g. `expression(g~g^-1)`.
- Never use Unicode super/subscript characters (`²`, `⁻¹`, `₂`), separate small
  text objects, or outlined text.

## Delivery

| Item | Rule |
| --- | --- |
| Default deliverable | **PDF** in `Output/` |
| PNG | Only on explicit request: final physical size, 600 dpi, transparent background, resolution written to the file |
| PDF | Editable text (Python `pdf.fonttype = 42`; R `cairo_pdf`); also the input for the PDF audits |
| Other formats | SVG, TIFF, PPTX and others only when explicitly requested; exception: for PPT or Word figures export a hand-off SVG with cm/mm root dimensions and live text to `Validation/<date>/handoff/`, then use `vector-ppt-word-pdf` |
| Size | Export at the final size; do not use `bbox_inches="tight"` or other cropping that changes it |
| QA files | Alignment JSON/SVG, collision reports and audit notes go to `Validation/`, never to `Output/` |

## How the automated QA applies

- Run `audit_pdf_text.py` on the delivered PDF with `--min-pt 4.5`. Normal text
  must report 7 pt; the reduced runs are native super/subscripts and are
  acceptable. Any run below 4.5 pt is an error.
- `validate_figure.py` checks for the default PDF; raster output is optional.
- Collision and alignment audits run unchanged.
