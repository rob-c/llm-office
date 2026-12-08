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
1. Call `ppt.deck_audit` and `ppt.read_theme` first to find untitled slides, wall-of-text slides (>80 words), overlapping shapes, table placeholders, missing speaker notes (when supported), and the deck's real theme colours.
2. Before moving or adding shapes on any slide, call `ppt.read_slide_geometry` to inspect exact bounding boxes and the `suggested_content_box` below the title.
3. Fix layout & visual consistency before adding new elements:
   - Resolve overlapping shapes with `ppt.move_shape` or `ppt.arrange_shape`.
   - Equalise card/column sizes with `ppt.match_size` (`width`, `height`, or `both`) and align with `ppt.align_shapes` (`top`, `left`, `distribute_h`, `distribute_v`).
   - Unify inconsistent title/body font sizes and colours across the deck with `ppt.normalize_typography`.
   - Tighten slides over 80 words into crisp bullets (`ppt.set_shape_bullets`) and move detail into speaker notes (`ppt.set_notes` when available; otherwise provide the speaker notes in your reply).
4. Upgrade key content into scannable visual structures using one-call composite builders:
   - 2–4 KPI/feature cards: `ppt.add_card_grid` (or single `ppt.add_callout_card`).
   - Sequential stages: `ppt.add_process_flow`.
   - Roadmaps/milestones: `ppt.add_timeline`.
   - Quantitative comparisons: `ppt.add_chart` (column/bar/line/pie, noting it is placed as a picture).
5. Keep every shape inside the 960×540 canvas, respect contrast warnings (`readableOn`), and if your model supports vision call `ppt.capture_slide` to verify the final slide visually.
6. Cite slides as `[slide N]`.
