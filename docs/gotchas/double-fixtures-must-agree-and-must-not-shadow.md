---
title: "A double whose _items disagrees with _names, and a scalar that shadows a collection"
kind: "gotcha"
summary: "In the Office double, `_items` must equal the number of `_names` or named lookups fail, and a scalar called `shapes` shadows the shapes collection — both look like adapter bugs."
tags: [testing, coverage, double, officejs, powerpoint, gotcha]
created: "2026-12-04T02:14:13.159Z"
updated: "2026-12-04T02:14:13.159Z"
---
`support/fake-office-run.mjs` takes `_items` (how many things a collection holds) and `_names` (what each is called). When the two disagree — `_items: 3` beside six names — the extra names are never in any collection, so a verb that asks for one gets "shape “a” not found" every round and everything behind that lookup stays dark. Making both numbers agree took `powerpoint/index.js` from **69% to 88% lines** with no change to any test.

```text
officeGlobal("PowerPoint", { scalars: {
  _items: 6,                                                 ← how many
  _names: ["Title 1", "Content Placeholder 2", "Shape 1",
           "a", "b", "c"],                                   ← what they are called
}});

align_shapes(["a","b","c"])   _items 3 → "shape “a” not found"  → HostError, geometry code dark
                              _items 6 → three boxes found      → align runs
```

## The second half of the same mistake

A fixture scalar named after an object-model member **shadows it**. `shapes: 3` (a count, for the snapshot text) made `slide.shapes` return the number 3, so the adapter's `slide.shapes.load(...)` became `(3).load is not a function`. The error looked like an adapter bug and was a fixture collision.

Rule: a scalar in the double may only use a name the object model does *not* use for an object. Counts belong in `_items`; `shapes`, `slides`, `tables`, `paragraphs`, `items`, `format`, `textFrame` are objects and stay proxies.

## How to find the next one

Ask the object model what it actually answered, rather than guessing:

```js
const slides = office.context.presentation.slides;
console.log(slides.items.length, typeof slides.getItem(0).shapes);
```

`typeof … === "number"` where an object was expected is a shadowed name; a collection length smaller than `_names` is an `_items` that disagrees.
