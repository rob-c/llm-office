---
name: ppt-slide-surgery
description: Condense a bloated PowerPoint deck into a tight executive storyline by reordering, hiding appendix slides non-destructively, and turning text walls into crisp comparison tables.
hosts: [powerpoint]
keywords: ["condense", "trim deck", "shorten presentation", "too many slides", "cut slides", "executive version", "move to appendix", "hide slides", "restructure deck", "tighten deck"]
version: 1
---

# PowerPoint Slide Surgery (Condense & Restructure)

Use this when the user asks to "condense this 30-slide deck to 10 slides", "cut this down for executives", "move detail slides to an appendix", "shorten this presentation", or "trim dense text walls".

## When to use
- A presentation has too many slides, redundant messages, or dense prose paragraphs and needs to be tightened into a crisp executive narrative without losing backup material.

## 1. Map the current deck storyline
1. Call `ppt.deck_audit` to see every slide's word count, shape count, overlap flags, and speaker notes status in one pass.
2. Call `ppt.find_text` or `ppt.list_shapes` on dense or near-duplicate slides to confirm what unique evidence each slide actually carries.

## 2. Propose a clear cut-and-keep map first
Before hiding or deleting slides, show a concise 1-table plan citing every slide (`[slide 1]` .. `[slide N]`):
- **Keep & tighten**: core storyline slides (target 1 message per slide, ≤ 50 words).
- **Merge / convert**: dense prose slides converted into a clean comparison table (`ppt.add_table` + `ppt.format_table_cell`) or 3-card summary (`ppt.add_card_grid`).
- **Move to Appendix & hide (default non-destructive)**: backup data/detail slides moved to the back via `ppt.move_slide` and hidden via `ppt.hide_slide` so nothing is permanently lost.

## 3. Execute cleanly
1. Reorder slides with `ppt.move_slide` to put the executive answer upfront and backup slides in an Appendix section.
2. Hide backup slides with `ppt.hide_slide` (only call `ppt.delete_slide` when the user explicitly requests permanent deletion).
3. Replace wordy bullet walls on kept slides with concise scannable bullets or structured tables, preserving full detail in speaker notes.

## 4. Verify
1. Re-run `ppt.deck_audit` to confirm active (unhidden) slide count, reduced word density, and zero layout overlaps.
2. Call `ppt.capture_slide` (when vision is available) on redesigned slides to confirm generous whitespace and readable typography.
