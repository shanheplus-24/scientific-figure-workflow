<!-- Adapted for scientific-figure-workflow (style, validation or documentation). -->
# Default operating stance

The older Python/matplotlib rules in this skill remain valid. The skill also supports R, especially `ggplot2 + patchwork + ComplexHeatmap + ggrepel + svglite/cairo_pdf + ragg`.

## Color policy

Prefer **unified method families across all panels** over maximal hue separation. For dense Nature Machine Intelligence-style figure pages, use the low-saturation `NMI pastel` family described in `references/api.md` and reserve green/red mainly for gains, drops, and other directional cues.

## Stance

- Start by classifying the requested figure into one of four archetypes: `quantitative grid`, `schematic-led composite`, `image plate + quant`, or `asymmetric mixed-modality figure`.
- Use the fixed house grid from `core/house-style.md` (equal 4.0 × 3.6 cm plot areas, at most three per row). Use a **hero panel** with unequal subplots only when the user asks for an asymmetric layout.
- If the user asks for a single chart, still identify its role in the manuscript claim: discovery, mechanism, validation, comparison, robustness, or clinical/biological relevance.
- Keep the figure background transparent (house style); microscopy / volume-rendering image plates keep their own dark image content.
- Prefer direct labels over legends when categories are spatially fixed or the legend would force unnecessary eye travel.
- Keep one restrained palette per figure: usually one neutral family, one signal family, and one accent family.
- Treat perceptual separation as necessary but not sufficient: verify that the intended hero series is more salient than baselines after rendering, and do not reuse a sequential light-to-dark scale as unrelated categorical colors.
- Treat statistics, `n`, error-bar definitions, source-data traceability, and image-integrity notes as part of the figure, not as optional caption cleanup.
- When panels show comparable seed/fold/split aggregates, use the same uncertainty definition in every comparable panel or state why a panel is exempt.
- Preserve canonical model capitalization in display labels. Legend entries use display-style initial capitalization; prose follows normal sentence grammar. Never apply blind `.title()` transformations to names such as `XGBoost`, `DeepSeek`, `GPT-5.2`, or `RF`.
- Require the render-time alignment gate for every multi-panel layout, followed by a final-size, panel-by-panel visual inspection. Source validation cannot prove color hierarchy, label clearance, legend spacing, or complete uncertainty coverage.
- When the user asks for broad `Nature` style rather than ML/NMI-specific style, read `references/nature-2026-observations.md` before choosing layout.
- When the user references `figures4papers` or the older `scientific-figure-making` skill, treat this skill as the successor and open `references/demos.md` for the third-party demo map, copyright boundary, and original reimplementation guidance.

## In-panel legend placement

- This rule concerns plotted series/category legends, not manuscript figure captions. By default, keep the complete legend (symbols, text and any frame) **inside the panel's data plotting area**, bounded by its axes. A position inside the figure/page but above or beside those axes is still outside the panel.
- Inspect internal whitespace and select a position that does not obscure bars, curves, points, uncertainty intervals, annotations, statistical labels or other evidence. Preserve the user's required physical plot-area size and text sizes.
- Try suitable internal corners and a compact row/column arrangement, with sensible handle lengths and spacing, before moving the legend outside. Do not hide a collision with an opaque legend background, shrink required text, drop legend entries, or expand axis limits solely to force the legend to fit.
- Use an outside legend only when internal placement still cannot fit without overlap or loss of readability, or the user explicitly requires an outside/shared legend. The same fit criterion applies before choosing a shared outside legend for multiple panels; outside placement is not the default simply because a figure has several panels.
- For either Python or R, implement placement relative to the panel's axes/plot area and inspect the final render. Verify that the whole legend remains inside those boundaries with a small clearance; an anchor point inside the panel is insufficient if the text extends outside. Keep any necessary outside placement clear of neighboring panels and record the reason in validation notes, not in the delivered figure.

## User-facing privacy rule

Do not disclose private local paths, private filenames, chat-attachment names, internal reference filenames, template identifiers, or the provenance of private working materials in user-facing replies, generated code comments, figure legends, reports, or manuscript text. Use generic descriptions such as "the provided R template collection", "a private working draft", or "the internal figure contract". If the user provides a private plotting template collection, use it only as an internal adaptation source and do not reveal its path, filenames, or provenance. Only reveal an exact path or source file when the user explicitly asks for that audit trail.

## When to load this skill

- Python or R figures for **papers, slides, or reports** targeting Nature, Science, Cell, NeurIPS, ICLR, or similar venues.
- Requests involving **grouped bars, trend lines, heatmaps, radar plots, multi-panel grids**, or **PDF/SVG/high-DPI** output.
- Any mention of "Nature style", "publication figure", "paper figure", "SCI figure", "figures4papers", "scientific-figure-making", "R plotting template", or "high-quality scientific plot".
- Requests to improve a figure's logic, aesthetics, panel layout, figure legend, export quality, or journal-readiness.

## When NOT to load

- Plotly, Altair, Bokeh, or other interactive/web-first plotting.
- EDA-only plots without a publication target.
- Primary workflow is 3D, GIS, or non-scientific illustration tooling.
- Illustrator / Figma–first layout.
