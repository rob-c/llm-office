---
title: "A fake DOM that models too little hides the branches behind a TypeError"
kind: "gotcha"
summary: "The fake textarea had no select(), so the pane's execCommand copy fallback threw a TypeError and its lines stayed uncovered — add the browser API to the double, then drive all three outcomes."
tags: [pane, harness, fake-dom, clipboard, gotcha]
created: "2026-12-05T16:47:56.081Z"
updated: "2026-12-05T16:47:56.081Z"
---
A fake DOM that models only what the tests happened to need leaves whole paths unreachable, and the symptom is a `TypeError` from deep inside the pane rather than a missing assertion. `src/ui/app.js` copies a config by selecting a textarea and asking the document to copy it; the fake `textarea` had no `select()`, so `copyTextSafe`'s fallback threw and its lines stayed dark for as long as the harness existed.

```text
copyTextSafe(text)
  1. navigator.clipboard.writeText   → if it works, done
  2. document.createElement("textarea"); ta.select(); document.execCommand("copy")
     ↑ the fake had no select(), so this branch threw a TypeError instead of running
  3. return false
```

## The fix, and what it unlocked

Add the API to the double, not a special case to the test:

```js
select() { this.selectionStart = 0; this.selectionEnd = String(this.value ?? "").length; }
setSelectionRange(start, end) { this.selectionStart = start; this.selectionEnd = end; }
```

With `select()` on the element, the scenario can drive all three outcomes: a real clipboard, no clipboard with `document.execCommand` answering true, and the same answering false.

## Two habits that follow

- **A `TypeError` naming a DOM method is a harness gap, not a pane defect.** Check the call is something a browser really has before changing the source.
- **Enumerate the API a file uses.** A quick `rg -o "\.[a-z][a-zA-Z]*\("` over the module lists the methods it calls; anything in that list the double lacks is a branch no test can reach.
