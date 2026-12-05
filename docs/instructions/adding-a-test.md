---
title: "Adding a test: one file per module, and the coverage map that enforces it"
kind: "instruction"
summary: "Put new tests in test/<module>.test.mjs, table-driven where a table exists; test/coverage-map.test.mjs fails if a new src/core or src/hosts module is never imported by a test."
tags: [tests, conventions, coverage, node-test, fakes]
created: "2026-12-04T00:45:20.852Z"
updated: "2026-12-04T10:57:02.364Z"
---
The suite runs on `node --test` with no dependencies, discovers any `test/*.test.mjs` automatically, and is meant to read as the specification of the module it names. `npm test` is the whole suite (66 files, ~2,070 tests at the time of writing); a single file is `node --test test/policy.test.mjs`.

## Where a test goes

- One file per module, named after the module: `src/core/policy.js` → `test/policy.test.mjs`. A file may instead name the *idea* when one module is a format or a subsystem: `test/a1-notation.test.mjs`, `test/sse-parsing.test.mjs`, `test/verb-previews.test.mjs`, `test/rule-tables.test.mjs`.
- Scripts are tested the same way, against a temporary home or output directory: `test/config-tool.test.mjs`, `test/sideload-state.test.mjs`, `test/build-and-audit.test.mjs`, `test/serve-audit.test.mjs`.
- Keep the project's conventions: `import assert from "node:assert/strict"`, `import test from "node:test"`, a header comment saying what claim the file makes and why it matters, then tests grouped under `// ─── section` rules.
- Where a table exists, loop over it and declare a `test()` per row. That is how each case is reported separately, and why ~1,900 `test(` call sites produce more tests than that.

```mermaid
flowchart TD
  A["test/*.test.mjs<br/>one file per module (or per idea)"] --> B["node --test<br/>npm test"]
  C["test/coverage-map.test.mjs"] -->|"walks imports from every test file"| D{"src/core or src/hosts<br/>module reached?"}
  D -->|yes| E["suite passes"]
  D -->|"no, and not src/ui/app.js"| F["fails, naming the module"]
  A --> G["pure module: values in, values out"]
  A --> H["clock, network or host: pass now / sleep / chat / runTool / adapter in"]
  A --> I["script: temp home or temp dist, never the real ones"]
```

## The guard that keeps it honest

`test/coverage-map.test.mjs` walks the import graph out of every test file and fails when a module under `src/core` or `src/hosts` is never reached. Adding `src/core/newthing.js` therefore requires a test that imports it, directly or through an already-imported module. The one deliberate exception, `src/ui/app.js`, is listed there with its reason: it needs a document and Office.js, and is exercised piecewise through the core modules it calls.

## Faking the host

- Excel: `test/excel-document-bridge.test.mjs` builds a fake workbook (worksheets, ranges with `load()` and `format`, tables) and an `Excel.run` that hands it to the body — enough for reads, writes, formatting, clearing and sheet actions.
- Word: `test/word-document-bridge.test.mjs` fakes `body`, `paragraphs`, `tables` and `getSelection()`.
- Outlook: `test/outlook-adapter.test.mjs` fakes `Office.context.mailbox` — compose fields are objects with `getAsync`/`setAsync`, and **Office calls them as either `(cb)` or `(coercionType, cb)`**: take the last argument as the callback or the fake throws "cb is not a function".
- Serving and bundling: `test/serve-audit.test.mjs` starts a real HTTP listener on port 0 and fetches from it; `test/build-and-audit.test.mjs` builds into a temp directory and serves those bytes back to the auditor.

## Two traps worth knowing

- A bare `{}` argument is a legitimate preview input (the model sends optional arguments only), so preview tests must not demand every placeholder be filled.
- `src/core/apiIndex.js` caches its index in a module-level variable, and `node --test` runs each file in its own process: a test that fills the cache belongs at the end of its file.
