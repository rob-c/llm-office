---
title: "A module that runs in Node and a browser needs the platform injected, not assumed"
kind: "architecture"
summary: "A module shared by the pane and Node must resolve node: lazily and take `platform`/`fetchImpl` as injectable parameters, or the browser branch can never be tested."
tags: [architecture, browser, node, injection, testing, assets]
created: "2026-12-04T09:48:06.538Z"
updated: "2026-12-04T09:48:06.538Z"
---
`src/core/apiIndex.js` is loaded by the pane *and* by Node, so it cannot import anything from `node:` at the top level — one such import stops the whole pane. It reads `references/officejs.json` two ways, and both are reachable in a test because the difference is injected: `process.getBuiltinModule("node:fs")` in Node, and `readAsset()` (a fetch, or the inlined copy a direct build carries) in a browser.

```text
fetchApiIndex(url, { platform, fetchImpl })
   ├─ platform?.getBuiltinModule  → loadApiIndex()   → fs.readFileSync, cached
   └─ no builtin module           → readAsset(url)   → fetch, or the inlined copy
```

## Why the seam exists

Without it, `node --test` always takes the filesystem branch — `process.getBuiltinModule` exists in Node — and the browser path is never exercised. The pane passes neither option, so the seam costs nothing at run time: `platform = globalThis.process` and `fetchImpl = fetch` by default, and a test passes `platform: null` or `{}` to say "act like a browser".

## The pattern, for any module that must run in both

- **Never import `node:` at the top level.** Resolve it lazily (`globalThis.process?.getBuiltinModule?.("node:fs")`) and throw a sentence the pane can show when it is not there: "the API index is not loaded: call fetchApiIndex() first".
- **Inject the platform, not the environment.** One parameter (`platform`) rather than a boolean flag, so a test can pass `null` for a browser and `{ getBuiltinModule: undefined }` for a half-shimmed environment, and both are the same road.
- **Cache with an explicit reset.** `fetchApiIndex(url, { reset: true })` clears the module-level cache so a test can drive the cold path; without it the second test in a file would silently exercise only the warm one.

The same shape appears in `core/assets.js` (`inlinedAssets()` for a direct build, `fetchImpl` for a served one) and `core/vision.js`; `test/vision-snapshot.test.mjs` drives all of them.
