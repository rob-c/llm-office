---
name: ppt-diagram-builder
description: Turn workflows, roadmaps, KPIs, or comparisons into crisp, non-overlapping PowerPoint visuals using spatial geometry maps and 1-call composite diagram builders.
hosts: [powerpoint]
keywords: ["diagram", "flowchart", "process flow", "timeline", "roadmap", "card grid", "kpi cards", "visualise", "visualize", "infographic", "chevron", "architecture diagram"]
version: 1
---

# PowerPoint Diagram & Visual Builder

Use this when the user asks to "draw a diagram", "make a timeline", "build a process flow", "create a 3-column card layout", or "visualise this roadmap".

## When to use
- Turning bullet points, milestones, KPIs, or multi-stage processes into structured, publication-ready slide visuals.

## Steps
1. Call `ppt.read_theme` and `ppt.read_slide_geometry` on the target slide first to get real theme accent colours and the unobstructed `suggested_content_box` below the title.
2. Pick the cleanest one-call composite builder instead of manually placing dozens of separate boxes:
   - **2–4 pillars / KPIs / options**: `ppt.add_card_grid` (auto-spaced cards with accent bars and contrast-checked text; or `ppt.add_callout_card` for a single hero stat).
   - **2–6 sequential stages / workflow**: `ppt.add_process_flow` (chevron arrows with captions underneath).
   - **2–6 dates / roadmap milestones**: `ppt.add_timeline` (horizontal rail, circular nodes, dates above, titles/details below).
   - **Quantitative series**: `ppt.add_chart` (`column`, `bar`, `line`, `pie` — tell the user it is placed as a picture and keep the source numbers in chat).
3. For custom architectures requiring arrows between specific boxes, use `ppt.add_shape`, then immediately tidy with `ppt.match_size` and `ppt.align_shapes` (`distribute_h` / `distribute_v` / `top`).
4. Check every tool result for `covers` or `contrast` warnings and resolve them immediately with `ppt.move_shape` or `ppt.arrange_shape`.
5. If your model supports vision, call `ppt.capture_slide` to verify spacing, readability, and zero overlapping text. Cite the slide as `[slide N]`.

## Never
- Never place shapes outside the 960×540 canvas or on top of the slide title.
- Never cram more than 6 steps onto one diagram slide — split across two slides instead.
