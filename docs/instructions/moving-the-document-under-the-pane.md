---
title: "How to move the document underneath a queued change"
kind: "instruction"
summary: "Reach the stale-apply guard by queueing a change in Review and applying another in Auto; reach the selection handlers only if the double supplies addHandlerAsync and addEventListener."
tags: [pane, changeset, stale, events, instruction]
created: "2026-12-05T17:38:52.816Z"
updated: "2026-12-05T17:38:52.816Z"
---
The pane's stale-document guard needs the document's version to move between queueing a change and applying it, and there is only one honest way to move it from a scenario: let the pane itself apply a *different* change from another mode. `adapter.bumpVersion()` exists, but the adapter is private to the pane.

```text
Review mode   "queue the first edit"   → card pending, changeset.documentVersion = 0
Auto mode     "apply the second edit"  → adapter.version() → 1
Review mode   apply the queued card    → applyChangeset sees 0 !== 1
                                       → { stale: true }, cards back to proposed,
                                         "The document changed since these edits were queued."
```

## The same shape for host events

`document.addHandlerAsync(DocumentSelectionChanged, …)` and `window.addEventListener("focus", …)` are both installed during boot and both only exist if the double has the API. The fake page has no `addEventListener`, so the focus listener is never attached unless the scenario supplies one:

```js
globalThis.addEventListener = (type, handler) => { listeners[type] = handler; };
listeners.focus?.();            // then fire it
globalThis.__selectionHandler(); // the one the Office double recorded
await new Promise((r) => setTimeout(r, 450));   // the 350ms debounce
```

## Why this is worth writing down

Both of these are "the branch that only runs when something outside the pane moves". They look untestable and are not — they are reachable through the product's own modes and its own event handlers, provided the double carries the API the handlers hang off.
