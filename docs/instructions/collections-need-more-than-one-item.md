---
title: "A collection with one item cannot reach align, distribute or a heading scan"
kind: "instruction"
summary: "An Office double needs collections with several named items (`_items`, `_names`) and a sweep that tries every enum value, or the multi-shape and multi-paragraph half of every adapter stays dark."
tags: [testing, coverage, adapters, double, sweep, instruction]
created: "2026-12-04T00:28:18.303Z"
updated: "2026-12-04T00:28:18.303Z"
---
A permissive proxy that answers every property still returns **one** item for every collection, and half of an Office adapter only exists when there are several. `align_shapes`, `distribute_shapes`, `reorder_shape`, the "is this new shape covering that text" check, a Word heading scan — all of them loop over `shapes.items` or `paragraphs.items` and do nothing useful with a single element.

```text
one item in every collection            three named items
  shapes.items[0] = (anything)            shapes.items = [Title 1, Content Placeholder 2, Shape 1]
  align_shapes  → find(1 of 1)            align_shapes  → Math.min over 3 boxes
  cover check   → at = 0, "mine" null     cover check   → the shapes behind it, their text
  heading scan  → nothing after it        heading scan  → a heading and a body after it
```

```js
officeGlobal("PowerPoint", {
  scalars: {
    title: "Introduction", shapes: 3, size: 2,
    _items: 3,                                     // three things in every collection
    _names: ["Title 1", "Content Placeholder 2", "Shape 1"],
  },
});
```

## Why the name matters as much as the count

A placeholder lookup is by name: `/^title/i` finds the title, `/content|body|subtitle/i` finds the body, and a verb that takes `shapes: ["Shape 1"]` looks for exactly that string. Three items called `Item 1`, `Item 2`, `Item 3` exercise the loop and fail every lookup. The same trick reaches a Word document with a `Heading 1` and a `Body Text` paragraph, and a sheet called `Sales` — the shape a person would recognise, not the neutral default.

## The other half of the sweep

Try every enum value a verb declares, not only the first and last: `chart_type`, `location`, `mode`, `apply_to` and `alignment` all have a branch per value, and `sampleVariants()` returns one argument set per declared enum. The last two are still "everything flipped" and "only what is required".

## What this is worth, measured

`powerpoint/index.js` 64% → 69%, `word/index.js` 78% → 85%, `excel/extra.js` 86% → 88% — from two changes to the double and none to the tests' assertions.
