---
name: ppt-deck-outline
description: Turn notes or a document into slides that use the deck's own layouts and theme.
hosts: [powerpoint]
keywords: ["deck", "presentation", "outline", "slides from", "make slides", "into slides", "slides on", "short deck"]
version: 1
---

# Building a deck from source material

Use this when the user says "make slides from this", "outline a deck", "six slides
on…", or pastes text and asks for a presentation.

## 1. Learn the template first

1. `ppt.snapshot` and `ppt.read_theme` — slide count, titles, and the deck's real theme colours.
2. `ppt.list_layouts` — the layouts that actually exist in this deck. Never invent a
   layout name.
3. If the deck already has slides, `ppt.read_slide_geometry` on an exemplar slide so you know
   its exact title/body zones before duplicating or adding visual layouts (`ppt.add_card_grid`,
   `ppt.add_process_flow`, `ppt.add_timeline`).

## 2. Plan before you build

Write the outline as prose in your answer *before* proposing any change:

```
1. Context        — why this matters now (3 bullets)
2. Options        — three approaches, one line each
3. Recommendation — the choice and the reason
4. Next steps     — owners and dates
```

Four to eight slides is a deck. Twelve is a report. Ask before exceeding eight.

## 3. Build it

For each planned slide, in one changeset:

- If an exemplar exists: `ppt.duplicate_slide` at the right position, then
  `ppt.set_shape_text` for each placeholder, and `ppt.set_notes` when available.
- Otherwise: `ppt.add_slide {layout}` with a real layout name, then the same
  substitutions.

Use `ppt.set_shape_bullets` for body content, never a single block of text with
line breaks — bullets are structure the user can edit later.

## 4. Speaker notes

Write notes that add something the slide does not say: the reason, the number
behind the number, the objection to expect. One short paragraph per slide. This is
the difference between a deck and a list.

## Rules

- Never create a slide with a layout that is not in `ppt.list_layouts`.
- Never change slides outside the ones the user asked about.
- Never delete a slide as part of "tidying up".
- Keep bullets under ~12 words. If a bullet needs a sentence, it is a note.
- If the source material contradicts itself, say so instead of choosing silently.
