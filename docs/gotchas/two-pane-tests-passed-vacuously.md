---
title: "Two pane tests passed vacuously: no attribute selectors, no window events"
kind: "gotcha"
summary: "The fake DOM matches no attribute selectors and has no window events, so the citation-click and focus tests asserted nothing; fix the double, then re-read any test that clicks and asserts ok(true)."
tags: [pane, fake-dom, vacuous-tests, coverage, gotcha]
created: "2026-12-05T17:53:15.442Z"
updated: "2026-12-05T17:53:15.442Z"
---
Two pane tests were passing without testing anything, and both for the same reason: the fake DOM answers a selector or a global in a way a browser never would. `insights.mjs` "clicked a citation" and asserted `ok(true)`; the citation buttons are found by `button.cite[data-anchor]`, and the fake element's `matchesSimple` knows only `#id`, `.class`, `tag` and whitespace descendants — so the list was empty, no listener was ever attached, and `state.adapter.navigate` at app.js:404 never ran. The same scenario patched `globalThis.addEventListener` **after** `startPane`, so the pane's focus listener at 509-511 had already been skipped.

```text
hard blocker (nothing the harness does can reach it)
  attribute selectors   querySelectorAll("button.cite[data-anchor]") → []   app.js:401-406
  window events         window === globalThis, no addEventListener        app.js:509-511
  Office document.settings  every pane double passes document: {}        app.js:2646-2653, 3327-3407, 3710-3721

soft (a scenario can install it in three lines)
  document.execCommand, navigator.clipboard, FileReader, input.files,
  setInterval shortening, an isSetSupported that throws
```

## What to do

Fix the double, not the test: add attribute-selector support to `matchesSimple`, install a real `EventTarget`-ish `addEventListener` on the fake window before `startPane`, and give at least one pane double an `Office.context.document.settings` with `get`/`set`/`saveAsync`. Then re-read the two scenarios that were vacuous — a test whose click has no listener passes for exactly as long as nobody looks.

## Reading a green test

`assert.ok(true, "…")` after a click asserts nothing. Assert the effect: the adapter saw `navigate`, the pane's text changed, the clipboard got the string.
