---
title: "Adding a test: one file per module, and the coverage map that enforces it"
kind: "instruction"
summary: "Put new tests in test/<module>.test.mjs, table-driven where a table exists; test/coverage-map.test.mjs fails if a new src/core or src/hosts module is never imported by a test."
tags: [tests, conventions, coverage, node-test, fakes]
created: "2026-12-04T00:45:20.852Z"
updated: "2026-12-05T16:05:34.241Z"
---
The suite runs on `node --test` with no dependencies, discovers any `test/*.test.mjs` automatically, and is meant to read as the specification of the module it names. `npm test` is the whole suite (85 files, ~5,090 tests at the time of writing, about 12 s); one file is `node --test test/policy.test.mjs`.

## Where a test goes

- One module, one file: `src/core/policy.js` → `test/policy.test.mjs`. A file may instead name the *idea* when one module is a format or a subsystem (`test/a1-notation.test.mjs`, `test/verb-contract.test.mjs`, `test/rule-tables.test.mjs`), or the *surface* when the point is a whole host (`test/outlook-adapter.test.mjs`).
- Scripts get the same treatment against a temporary home or output directory: `test/config-tool.test.mjs`, `test/sideload-state.test.mjs`, `test/build-and-audit.test.mjs`, `test/serve-audit.test.mjs`.
- Header comment saying what claim the file makes, `// ─── section` rules, table-driven loops so each case is reported separately (~2,000 `test(` call sites produce more tests than that).

```mermaid
flowchart TD
  A["test/*.test.mjs<br/>module, idea or surface"] --> B["node --test"]
  C["test/coverage-map.test.mjs"] -->|"walks imports from every test file"| D{"src/core or src/hosts<br/>module reached?"}
  D -->|yes| E["passes"]
  D -->|"no, and not src/ui/app.js"| F["fails, naming the module"]
  A --> G["pure: values in, values out"]
  A --> H["host: support/fake-hosts.mjs"]
  A --> I["script: temp home or temp dist"]
  H --> J["Excel workbook · Word document · PowerPoint deck · Outlook mailbox"]
```

## Faking a host: `support/fake-hosts.mjs`

One shared fake per Office app, in the batched shape Office uses (`load(...)`, then one `sync()`):

- `fakeExcel()` — a workbook with one sheet, ranges (values, formulas, `format`, `dataValidation`, `conditionalFormats`, `sort`), tables, charts, pivots, slicers, named ranges, comments. `sheet.name` changes when a sheet is renamed, and `worksheets.getItem(name)` throws `ItemNotFound` for anything else, so the adapter's own lookups are exercised.
- `fakeWord()` — body, paragraphs (with `insertText` returning a range whose `style` can be set), tables, selection, fields, sections, comments. A stub that returns `undefined` from `insertParagraph` breaks six verbs with "cannot set properties of undefined (setting 'style')" — that is what the plot needs to return.
- `fakePpt()` — a deck with slides, shapes (text frame, fill, line), a master with layouts, notes and a canvas of 960 × 540.
- `fakeOffice` for the Outlook mailbox is in `test/outlook-adapter.test.mjs`: compose fields are objects whose `getAsync` takes `(cb)` **or** `(coercionType, cb)`, so the fake must read the last argument as the callback.

Anything an adapter asks for that the fake does not provide should throw loudly: a fake that answers everything hides the bug it exists to catch.

## Property tests: a seeded generator, one test per case

For a layer whose input comes from the model — addresses, formulas, prose — the examples you think
of are not the interesting ones. Two files do it this way and are the model to copy:
`test/address-properties.test.mjs`, `test/text-properties.test.mjs`, `test/settings-properties.test.mjs`,
`test/history-context-properties.test.mjs`, `test/suggestion-properties.test.mjs`,
`test/changeset-properties.test.mjs`, `test/plan-properties.test.mjs` and
`test/fence-and-media-properties.test.mjs`.

- Generate the inputs once at module level from a **seeded** generator (`mulberry32`, about six lines,
  no dependency), so a failure names an input you can paste back into a one-liner.
- Declare **one `test()` per generated case** (`for (const [index, pair] of CASES.entries()) test(...)`),
  not one test looping forty cases: the failing name should be the input, not "the diff is wrong".
- Assert a *property*, not an output: `same+del === before` and `same+ins === after`; `overwritten <=
  changed`; no `<` in rendered HTML except the module's own tags; `bounds` and `fromBounds` are
  inverses. Each is a claim that survives a change of implementation.
- Keep the generator's alphabet full of the shapes that break renderers: `<script>`, an unclosed
  fence, a bare `&`, zero-width characters, emoji, a right-to-left mark.

## Two traps worth knowing

- A bare `{}` argument is a legitimate preview input (the model sends optional arguments only), so preview tests must not demand every placeholder be filled.
- `src/core/apiIndex.js` caches its index in a module-level variable, and `node --test` runs each file in its own process: a test that fills the cache belongs at the end of its file.
- `createActionRunner` needs the catalogue imported (`import "../src/core/catalogue.js"`) or every verb looks unknown; the same applies to any test that drives the runner rather than a module directly.
