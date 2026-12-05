---
title: "A contextual Office API needs a timeout and an unavailable state"
kind: "gotcha"
summary: "Optional callback-style APIs on Office.context (such as sensitivityLabels.getAsync) may be absent, throw synchronously, or never invoke their callback — always race a short timeout and treat unavailable as a normal state."
tags: [office-js, labels, timeout, resilience, gotcha]
created: "2026-12-05T22:00:00.000Z"
updated: "2026-12-05T22:00:00.000Z"
---
Preview or host-version-dependent properties on `Office.context` (such as `Office.context.sensitivityLabels`) are not guaranteed to exist across desktop, web, Mac, and older perpetual Office builds. Even when present, callback-based `getAsync(cb)` methods can fail, throw synchronously, or never settle.

## The required pattern (`src/core/labels.js`)

1. Check feature presence before calling: if `office?.context?.sensitivityLabels?.getAsync` is not a function, return `{ status: "unavailable", label: null, reason }` synchronously without throwing.
2. Wrap the `getAsync(cb)` call in `try/catch` and guard against double callbacks with a `settled` flag.
3. Race an **800 ms** timeout (the same defensive pattern `officeReady()` uses) so a hung host callback can never stall `boot()` or `refreshDocumentHints()`.
4. Render `"unavailable"` as a quiet, first-class UI state (`Labels unavailable`), never as a crash or modal error.
