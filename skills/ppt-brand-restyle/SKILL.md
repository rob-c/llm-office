---
name: ppt-brand-restyle
description: Harmonize a mixed-source PowerPoint deck into one cohesive brand theme, palette, typography, table style, and consistent terminology with visual verification.
hosts: [powerpoint]
keywords: ["restyle", "rebrand", "brand colors", "brand theme", "palette", "consistent fonts", "standardize deck", "terminology sweep", "harmonize slides", "make slides match"]
version: 1
---

# PowerPoint Brand Restyle & Terminology Harmonizer

Use this when the user asks to "rebrand this deck", "make all slides match our brand palette", "standardize fonts and colors across copied slides", "restyle this presentation", or "replace an old product name across every slide".

## When to use
- Slides pasted from different decks have clashing fonts, sizes, background colors, shape fills, or outdated brand terminology.

## 1. Establish the target brand tokens first
1. Call `ppt.read_theme`, `ppt.list_layouts`, and `ppt.deck_audit` to see the deck's native palette, available slide layouts, font drift, and contrast issues.
2. Confirm the target palette (primary accent, secondary accent, dark ink, muted neutral, slide background) and font family — defaulting to the deck's existing theme tokens from `ppt.read_theme` unless the user specifies brand hex colors.

## 2. Apply deck-wide harmony cleanly
1. **Terminology / product-name sweep** (if requested): Call `ppt.find_text` first to preview hits, then `ppt.replace_text_everywhere` for exact global replacement across slides and notes.
2. **Typography normalization**: Call `ppt.normalize_typography` to unify title, subtitle, and body fonts/sizes/colors across all slides in one pass.
3. **Slide backgrounds & layouts**: Apply consistent clean backgrounds (`ppt.set_slide_background`) and valid layouts (`ppt.apply_layout` using names from `ppt.list_layouts`).
4. **Shape & table harmony**: Inspect key slides with `ppt.list_shapes` and `ppt.read_slide_geometry`, then unify card fills/borders (`ppt.set_shape_style`, `ppt.format_shape`) and table header/zebra colors (`ppt.format_table_cell`) while maintaining WCAG AA contrast.

## 3. Visual verification loop
1. Re-run `ppt.deck_audit` to confirm zero font-drift, contrast, or overlap regressions.
2. Call `ppt.capture_slide` (when vision is available) on the title slide and 2–3 representative content slides to verify visual cohesion.
3. Report: palette & font applied, slides updated (`[slide 1]`, `[slide 4]`), terminology replacements made, and any locked master elements that require Slide Master editing.
