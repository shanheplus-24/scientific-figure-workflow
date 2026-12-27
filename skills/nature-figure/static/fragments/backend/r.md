<!-- Adapted for scientific-figure-workflow (style, validation or documentation). -->
# Backend: R (ggplot2 / patchwork / ComplexHeatmap)

**R-only execution rule.** When the user has selected R, do all figure drawing, previewing, exporting, and visual QA in R. Do not call matplotlib/seaborn or any Python graphics device to create a temporary preview, fallback export, or layout approximation. If `Rscript`/R or required R packages are missing, pause rendering, continue independent script or data checks, and report the exact blocker. You may still write the R script, provide install commands (for example `install.packages(...)`), or ask permission to install dependencies, but do not cross-render the figure in Python.

## R quick-start

```r
library(ggplot2)
library(patchwork)
source("skills/nature-figure/scripts/panel_alignment.R")

# House style (core/house-style.md). ggplot linewidth is not in points:
# convert a stroke of `pt` points to ggplot linewidth units.
pt_lw <- function(pt) pt * 96 / 72 / ggplot2::.pt

theme_house <- function() {
  theme_classic(base_size = 7, base_family = "Graphik") +
    theme(
      text = element_text(size = 7, family = "Graphik", colour = "black"),
      axis.title = element_text(size = 7),
      axis.text = element_text(size = 7, colour = "black"),
      axis.text.x = element_text(margin = margin(t = 3.5, unit = "pt")),
      axis.text.y = element_text(margin = margin(r = 3.5, unit = "pt")),
      axis.title.x = element_text(margin = margin(t = 4, unit = "pt")),
      axis.title.y = element_text(margin = margin(r = 4, unit = "pt")),
      axis.line = element_line(linewidth = pt_lw(0.8), colour = "black"),
      axis.ticks = element_line(linewidth = pt_lw(0.8), colour = "black"),
      axis.ticks.length = unit(3, "pt"),
      legend.title = element_text(size = 7),
      legend.text = element_text(size = 7),
      strip.text = element_text(size = 7),
      plot.title = element_text(size = 7),
      plot.tag = element_text(size = 7, family = "Graphik Semibold", face = "plain"),
      panel.grid = element_blank(),
      plot.background = element_rect(fill = "transparent", colour = NA),
      panel.background = element_rect(fill = "transparent", colour = NA),
      legend.background = element_rect(fill = "transparent", colour = NA),
      legend.key = element_rect(fill = "transparent", colour = NA)
    )
}
theme_set(theme_house())
update_geom_defaults("line", list(linewidth = pt_lw(1.0)))
update_geom_defaults("path", list(linewidth = pt_lw(1.0)))

# Exact plot areas: 4.0 x 3.6 cm for every layout. 2-per-row (2 or 4 panels)
# keeps the three-column grid and is not enlarged: the figure is as wide as the
# first two columns and sits at the left of the 18 cm page. At most three per row.
house_layout <- function(n) {
  ncol <- if (n == 1) 1 else if (n %in% c(2, 4)) 2 else 3
  nrow <- ceiling(n / ncol)
  w <- 4.0
  gap <- (18 - 1.3 - 0.4 - 3 * w) / 2
  h <- w * 3.6 / 4.0
  list(
    ncol = ncol, nrow = nrow, w_cm = w, h_cm = h,
    fig_w_cm = if (ncol == 3) 18 else 1.3 + ncol * w + (ncol - 1) * gap + 0.4,
    fig_h_cm = 0.5 + nrow * h + (nrow - 1) * 1.4 + 1.0
  )
}

house_patchwork <- function(plots) {
  L <- house_layout(length(plots))
  fig <- wrap_plots(plots, ncol = L$ncol) +
    plot_layout(
      widths = unit(rep(L$w_cm, L$ncol), "cm"),
      heights = unit(rep(L$h_cm, L$nrow), "cm")
    )
  if (length(plots) > 1) fig <- fig + plot_annotation(tag_levels = "a")
  attr(fig, "house_layout") <- L
  fig
}

save_house_r <- function(plot, prefix, qa_prefix, width_cm, height_cm, dpi = 600,
                         png = FALSE, handoff_svg = NULL) {
  w <- width_cm / 2.54
  h <- height_cm / 2.54
  if (inherits(plot, "patchwork")) {
    # Run after every layout-affecting change, before export.
    require_patchwork_panel_alignment(
      plot,
      manifest_path = paste0(qa_prefix, ".alignment-layout.json"),  # Validation/
      report_path = paste0(qa_prefix, ".alignment.json"),
      overlay_svg = paste0(qa_prefix, ".alignment.svg"),
      width_in = w,
      height_in = h,
      tolerance_pt = 1.5,
      gutter_tolerance_pt = 1.5,
      strict = TRUE
    )
  }
  # PDF is the default; PNG only on request.
  if (png) {
    ragg::agg_png(paste0(prefix, ".png"), width = w, height = h, units = "in",
                  res = dpi, background = "transparent")
    print(plot)
    dev.off()
  }
  grDevices::cairo_pdf(paste0(prefix, ".pdf"), width = w, height = h,
                       family = "Graphik", bg = "transparent")
  print(plot)
  dev.off()
  # PPT/Word hand-off: create the destination under Validation/<date>/handoff.
  if (!is.null(handoff_svg)) {
    svglite::svglite(handoff_svg, width = w, height = h, bg = "transparent")
    print(plot)
    dev.off()
    # Set physical root size without changing the viewBox or live text.
    svg <- xml2::read_xml(handoff_svg)
    xml2::xml_set_attr(xml2::xml_root(svg), "width", sprintf("%.6fcm", width_cm))
    xml2::xml_set_attr(xml2::xml_root(svg), "height", sprintf("%.6fcm", height_cm))
    xml2::write_xml(svg, handoff_svg)
  }
}

# Example
# fig <- house_patchwork(list(p_a, p_b, p_c))
# L <- attr(fig, "house_layout")
# save_house_r(fig, "Output/figure1", "Validation/figure1", L$fig_w_cm, L$fig_h_cm)
```

- Super/subscripts use plotmath, e.g. `labs(y = expression(Uptake~(g~g^-1)))`, `expression(MgCl[2])`; never Unicode characters such as `²` or `⁻¹`.
- Axis ranges start and end on major ticks with no padding, e.g. `b <- pretty(x); scale_x_continuous(limits = range(b), breaks = b, expand = expansion(0))`; extend to the next break when a legend needs room.
- Minor ticks are 1.5 pt; on ggplot2 ≥ 3.5 set `axis.minor.ticks.length = unit(1.5, "pt")` when minor ticks are shown.
- With absolute `widths`/`heights`, patchwork keeps each plot area exact and centres the grid inside the 18 cm device.
- Export SVG or TIFF only when explicitly requested, except the PPT/Word hand-off SVG. Verify Graphik Semibold resolves to the real installed face (not a synthetic bold), mathematical symbols use Latin Modern Math, and SVG retains live text; if the R graphics device cannot meet these requirements, report the blocker rather than silently substituting fonts.

## Going deeper

- `references/r-workflow.md` — the R plotting workflow when the user provides R scripts, templates, or data.
- `references/r-template-index.md` — adapt a user-provided or private R template collection without exposing source paths.
- `references/design-theory.md` — typography, color theory, layout rationale, export policy (backend-agnostic).
- `references/nature-2026-observations.md` — real Nature page archetypes to match before choosing layout.
- `scripts/validate_figure.py` — dependency-free static R source preflight before running R and inspecting the rendered outputs.
- `scripts/audit_pdf_text.py` — inspect the final R-generated PDF with `--min-pt 4.5`; normal text must be 7 pt, smaller runs are native super/subscripts.
- `scripts/panel_alignment.R` plus `scripts/audit_panel_alignment.py` — mandatory render-time patchwork/gtable alignment gate for every multi-panel figure; declare comparable groups explicitly for asymmetric layouts.
- `scripts/audit_figure_collisions.py` — mandatory backend-neutral geometry audit after every generated or layout-affecting revision; its optional marked PDF is QA-only and does not replace the R export.
