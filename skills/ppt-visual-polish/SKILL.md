---
name: ppt-visual-polish
description: Audit a PowerPoint deck for untitled slides, dense text, overlaps, alignment, KPI callout cards, and cohesive theme styling.
hosts: [powerpoint]
keywords: [polish, design, align, overlap, kpi, cards, visual, layout, audit, deck]
version: 1
---

# PowerPoint Visual Polish

## When to use
- User asks to clean up, polish, align, or visually upgrade a slide deck.
- User wants KPI callout cards, dark/light theme backgrounds, or overlap/clutter fixes.

## Steps
1. Call `ppt.deck_audit` and `ppt.read_theme` first to find untitled slides, wall-of-text slides (>80 words), overlapping shapes, placeholders, and the deck's real theme colours.
2. Fix layout issues before adding visuals:
   - Resolve overlapping text shapes with `ppt.move_shape` or `ppt.arrange_shape`.
   - Align cards, boxes, or columns cleanly with `ppt.align_shapes` (`top`, `left`, `distribute_h`, `distribute_v`).
   - Tighten slides over 80 words into crisp bullets (`ppt.set_shape_bullets`) and move detail into speaker notes (`ppt.set_notes`).
3. Upgrade key numbers into scannable visuals with `ppt.add_callout_card` (using theme accent colours) or `ppt.add_chart` (column/bar/line/pie).
4. Keep every shape inside the 960×540 slide canvas and respect contrast warnings (`readableOn`).
5. Cite slides as `[slide N]`.
