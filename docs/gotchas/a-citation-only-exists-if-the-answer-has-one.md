---
title: "A citation button exists only if the answer contains a citation"
kind: "gotcha"
summary: "Citation buttons are re-read from freshly rendered innerHTML, so the only way to reach that chain is an answer containing a citation — and select by class, since the fake DOM matches no attributes."
tags: [citations, pane, markdown, testing, gotcha]
created: "2026-12-05T17:35:14.487Z"
updated: "2026-12-05T17:35:14.487Z"
---
An answer is rendered through `node.innerHTML = renderMarkdown(linkifyCitations(text))`, and the citation buttons are **re-read out of that markup** afterwards to have their listeners attached. Nothing in the source tree imports them, no variable holds them, and the only way to test the chain is to write an answer that contains a citation and click what the renderer made.

```text
answer text: "The error is in [Sales!A1](excel:Sales!A1) — …"
        │
        ├ linkifyCitations(text, { host })   → markdown whose link is a citation anchor
        ├ node.innerHTML = renderMarkdown(…) → <button class="cite" data-anchor="excel:Sales!A1">
        └ for (button of node.querySelectorAll("button.cite[data-anchor]"))
              button.addEventListener("click", … adapter.navigate(anchor) …)
```

## What the scenario has to do

```js
const stub = await startStub({ chat: () => ({ frames: [textChunk("… [Sales!A1](excel:Sales!A1) …"), DONE] }) });
// then, after the answer:
const cite = document.querySelectorAll("button").find((b) => /cite|citation/.test(b.className ?? ""));
cite.click();
```

Selecting by class rather than by `button.cite[data-anchor]` matters: the fake DOM matches no attribute selectors, so the attribute-qualified selector finds nothing and the test looks like the feature is missing.

## Why it was dark

A citation only exists if the *model* writes one, so every earlier scenario's answer — "Done.", "Here is the draft." — rendered plain text. The feature is real, the code is ordinary, and it had never been asked for.
