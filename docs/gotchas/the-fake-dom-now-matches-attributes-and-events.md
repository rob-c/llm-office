---
title: "Attribute selectors and window events: what the fake DOM could not do"
kind: "gotcha"
summary: "The fake DOM matched no attribute selectors and the fake window was not an EventTarget, so the citation-click and focus handlers were unreachable; both are fixed, and a click must assert an effect."
tags: [pane, fake-dom, selectors, events, coverage]
created: "2026-12-05T17:57:51.344Z"
updated: "2026-12-05T17:57:51.344Z"
---
The fake DOM's selector engine understood `#id`, `.class`, `tag` and whitespace descendants, and the installed `window` was Node's global, which is not an `EventTarget`. Between them those two omissions made `src/ui/app.js:401-406` (wire a click on each citation the markdown renderer produced) and `509-511` (re-read the selection when the pane regains focus) unreachable — with no error, because an empty `querySelectorAll` and a skipped `?.` call both look like "nothing to do".

```text
before                                  after
  querySelectorAll("button.cite[data-anchor]") → []      → the buttons
  window.addEventListener("focus", …)          → TypeError swallowed by `?.`
  globalThis.listenerCount("focus")            → undefined
```

## What the double has now

`matchesSimple` parses one compound selector — tag, `.class`, `#id` and `[attr]` / `[attr="value"]` in any combination — and `installEventTarget(target)` gives the global and `document` `addEventListener`, `removeEventListener`, `dispatchEvent`, plus `fire(type)` and `listenerCount(type)` for tests. `installBrowser` calls it for both.

## The rule this leaves behind

A test that clicks and then asserts `ok(true)` is not a test. Assert the effect: the adapter was asked to navigate, the pane's text changed, the clipboard holds the string. Two tests in this repository were passing that way, and the fake answered "nothing there" to both.
