---
title: "Drag handlers live on the container, and settled() never returns with a change pending"
kind: "gotcha"
summary: "Drop handlers sit on `.composer`, not the textarea, and `dragleave` needs `contains()` — which the fake DOM lacked; and after a settings change wait on the control, not `settled()`."
tags: [pane, drag, fake-dom, harness, gotcha]
created: "2026-12-05T17:11:21.243Z"
updated: "2026-12-05T17:11:21.243Z"
---
The composer's drag-and-drop handlers live on the `.composer` **container**, not on the textarea inside it, and `dragleave` asks `e.currentTarget.contains(e.relatedTarget)` to tell "leaving the composer" from "moving between two children of it". The fake DOM had no `contains()`, so that ask threw a `TypeError` and the whole drag path was unreachable. A second trap in the same area: after a settings change the screen redraws, but `settled()` never returns while a change is pending — wait on the control, not on the pane.

```text
.composer            ← ondragover / ondragleave / ondrop
  └── #input (textarea)      ← the drop target people aim at, and not the one that listens

dragleave on a child  → currentTarget.contains(relatedTarget) === true  → keep the highlight
dragleave on the box  → relatedTarget is outside                        → clear it
```

## What to add to the double

```js
contains(node) {
  if (!node) return false;
  for (let at = node; at; at = at.parentElement ?? at.parentNode) if (at === this) return true;
  return false;
}
```

## Waiting after a change

```js
box.checked = !was;
box.dispatchEvent({ type: "change" });
await waitFor(() => Boolean(document.getElementById(id)?.checked) === !was, `${id} to be redrawn`);
// not await settled(document): a pending change keeps `state.streaming`/applying alive, and
// settled() then waits out its fifteen seconds and fails.
```
