---
title: "Inline SVG for the logo must not carry an xmlns"
kind: "gotcha"
summary: "The pane's header mark is inline SVG with no xmlns attribute: adding one puts www.w3.org into dist/index.html, which the page's address test fails on. The favicon is a data: PNG for the same reason."
tags: [logo, svg, csp, build, tests, network-contract]
created: "2026-12-03T12:07:22.372Z"
updated: "2026-12-03T12:07:22.372Z"
---
The pane draws the llm-office mark in its header from a string of SVG in `src/ui/logo.js`, set with `innerHTML` where a character glyph used to be. That string has no `xmlns`, and adding one breaks the build's tests: the HTML parser puts a `<svg>` element in the SVG namespace by itself, while an `xmlns="http://www.w3.org/2000/svg"` attribute would ship the address `www.w3.org` inside `dist/index.html`. `test/bundle.test.mjs` fails on any address in the page that `URL_INVENTORY` does not explain, and it names `www.w3.org` explicitly.

```mermaid
flowchart LR
  A["src/ui/logo.js<br/>inline SVG, no xmlns"] -->|bundled| B["dist/index.html"]
  B -->|"rg https?://"| C{"address in the page"}
  C -->|none| D["test passes"]
  C -->|"xmlns added"| E["www.w3.org ships<br/>test fails"]
  F["scripts/icons.mjs<br/>icon(16), icon(32)"] -->|"base64 data: URL"| B
  G["assets/logo.svg<br/>standalone file"] -->|"needs xmlns"| H["served as a file, not inlined"]
```

The same rule decides the favicon. A `<link rel="icon" href="icon-32.png">` would be a file the page has to fetch (a destination the network contract would have to explain), and `data:image/svg+xml` would reintroduce the namespace address. So `scripts/build.mjs` inlines `icon(16)` and `icon(32)` as `data:image/png;base64,…` — `img-src data:` is already in the policy, so nothing is loosened and nothing is fetched.

## What to do

- Never write an `xmlns` into SVG that ends up in `dist/index.html`. Files under `assets/` are standalone SVG documents and do need it; only the inlined copy must go without.
- `test/logo.test.mjs` checks `/svg[^>]*xmlns/` rather than the word, because the comment in `src/ui/logo.js` mentions `xmlns` on purpose.
- If the favicon ever has to be an SVG, it has to be a same-origin file, and then the network contract needs a new sentence and the README's destination table a new row.

## Why it is easy to get wrong

Every editor and every "export SVG" button adds the namespace, and an inline `<svg>` without it looks wrong to anyone who has only ever written SVG as a standalone file. It renders identically.
