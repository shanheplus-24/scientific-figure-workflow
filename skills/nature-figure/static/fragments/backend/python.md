<!-- Adapted for scientific-figure-workflow (style, validation or documentation). -->
# Backend: Python (matplotlib / seaborn)

**Python-only execution rule.** When the user has selected Python, do all figure drawing, previewing, exporting, and visual QA in Python. Do not call R/ggplot2, ComplexHeatmap, patchwork, or any R graphics device to create a temporary preview, fallback export, or layout approximation. If Python or required Python plotting packages are missing, pause rendering, continue independent script or data checks, and report the missing dependency. You may still write the Python script, provide `pip`/environment install commands, or ask permission to install dependencies, but do not cross-render the figure in R.

## Python quick-start

```python
# Copy house_layout.py and audit_panel_alignment.py beside the plotting source,
# or add the skill's scripts directory to PYTHONPATH before importing them.
from house_layout import new_house_figure, save_house
from audit_panel_alignment import require_matplotlib_panel_alignment

# House style (core/house-style.md): Graphik 7 pt everywhere, 0.8 pt axes/ticks,
# 1.0 pt data lines, 3/1.5 pt ticks, transparent background, exact
# 4.0 x 3.6 cm plot areas (2-per-row layouts use the first two of three columns).
fig, axes, layout = new_house_figure(3)          # a, b, c in one 18 cm row

axes[0].set_ylabel(r"Uptake ($\mathregular{g\ g^{-1}}$)")   # native superscript
axes[1].set_xlabel(r"$\mathregular{MgCl_{2}}$ (wt%)")      # native subscript

def save_pub_py(fig, prefix, qa_prefix):
    # Run after every layout-affecting change, before export. Single-panel
    # figures record NOT APPLICABLE; unresolved multi-panel geometry blocks.
    require_matplotlib_panel_alignment(
        fig,
        json_out=f"{qa_prefix}.alignment.json",      # Validation/
        overlay_svg=f"{qa_prefix}.alignment.svg",    # Validation/
        tolerance_pt=1.5,
        gutter_tolerance_pt=1.5,
        require_panel_labels=len(fig.axes) > 1,
        strict=True,
    )
    return save_house(fig, prefix)   # Output/<name>.pdf; pass png=True only on request
    # For PPT/Word figures also pass handoff_svg="Validation/<date>/handoff".
```

- Do not use `bbox_inches="tight"`, `tight_layout()` or `constrained_layout`; they change the fixed plot areas or final width.
- Export SVG or TIFF only on explicit request, except the PPT/Word hand-off SVG; keep `svg.fonttype = "none"`, physical cm/mm root dimensions and the same figure size.
- Write super/subscripts with mathtext (`^{}` / `_{}` inside `\mathregular{}`), never with Unicode characters such as `²` or `⁻¹`.
- Use `text.usetex = True` only when LaTeX is installed and the user wants LaTeX typesetting; keep Graphik 7 pt and Latin Modern Math for formulae.

## Going deeper

- `references/api.md` — Python PALETTE, helper function signatures, validation rules.
- `references/template-catalog.md` — validated CSV-driven volcano, ROC, dot-plot, marginal, and paired templates backed by `scripts/plot_templates.py`.
- `references/common-patterns.md` — hero panels, legend-only axes, dark image plates, asymmetric layouts.
- `references/chart-types.md` — radar, 3D sphere, fill_between, scatter patterns.
- `references/tutorials.md` — end-to-end walkthroughs for bars, trends, heatmaps.
- `references/demos.md` — third-party figures4papers demo map, copyright boundary, and original Python reimplementation guidance.
- `scripts/validate_figure.py` — dependency-free source preflight before rendering and visual QA.
- `scripts/house_layout.py` — house rcParams, exact plot-area grid, panel labels and PDF export with optional PNG and hand-off SVG; `--self-test` checks the geometry.
- `scripts/audit_pdf_text.py` — dependency-free `Tf` scan of exported PDF text runs; run with `--min-pt 4.5` and confirm normal text is 7 pt (smaller runs are native super/subscripts).
- `scripts/audit_panel_alignment.py` — mandatory render-time Matplotlib axes alignment gate for every multi-panel figure; call `require_matplotlib_panel_alignment()` after the final layout draw and before export.
- `scripts/audit_figure_collisions.py` — mandatory PyMuPDF geometry audit after every generated or layout-affecting revision; fix text-text, text-stroke and clipping FAIL findings before delivery.
- `scripts/figure_safety.py` — strict monotone interpolation and annotation placement above uncertainty extents.
