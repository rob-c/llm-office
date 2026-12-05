---
title: "The fake DOM matches no attribute selectors, and the settings screen has two paste boxes"
kind: "gotcha"
summary: "The pane harness's fake DOM supports tag/.class/#id selectors only — an `input[placeholder=\"…\"]` selector silently matches nothing, and the settings screen has two `.sync-paste-box` textareas."
tags: [pane, harness, fake-dom, selectors, gotcha]
created: "2026-12-05T16:36:59.490Z"
updated: "2026-12-05T16:36:59.490Z"
---
The pane harness's fake DOM matches element selectors (`tag`, `.class`, `#id`) and **no attribute selectors**, so `document.querySelector('input[placeholder="/command"]')` returns `null` and `typeInto` throws `Cannot set properties of null`. Find a field by its property instead. The settings screen compounds it by holding two `.sync-paste-box` textareas — the config paste box and the skill prompt — so the first match is usually the wrong one.

```text
document.querySelectorAll(selector)      matches: tag · .class · #id · descendant
                                         not:     [placeholder="…"] · :has(…) · [type=checkbox]

input[placeholder="/command"]   → null  → typeInto throws on a null
inputs().find(n => n.placeholder.includes("/command"))   → the field
```

```js
const byPlaceholder = (needle) => document.querySelectorAll("input").find((n) => String(n.placeholder ?? "").includes(needle));
const promptBox = document.querySelectorAll("textarea").find((n) => String(n.placeholder ?? "").includes("Reusable instructions"));
```

## Two more traps in the same screen

- **`pasteConfig()` is a toggle**: `pasteOpen = !pasteOpen`, so clicking "Paste config" twice closes the box it opened.
- **The credential is included by default** (`let includeSecrets = true`); the checkbox `.sync-secret-toggle input` is what turns it off, and a test asserting the opposite is asserting the opposite of the shipped behaviour.

## Why it is worth writing down

Each of these fails as a `null` far from its cause, or as a thirty-second `waitFor` timeout. Naming a field by what a person reads on screen keeps the scenario legible and survives a class rename.
