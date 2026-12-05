---
title: "A permissive proxy, not a simulator, is how the Office adapters get covered"
kind: "gotcha"
summary: "Cover the Office.js adapters with a permissive proxy double (`support/fake-office-run.mjs`) and a sweep over every catalogue verb, not with a hand-written fake per object model."
tags: [testing, coverage, officejs, adapters, proxy, gotcha]
created: "2026-12-03T22:44:37.860Z"
updated: "2026-12-03T22:44:37.860Z"
---
The four host adapters are ~5,800 lines of `run(context => …)` against the Office object model, and a hand-written double per object (tables, pivots, charts, conditional formats, sorts, content controls, slides) is a second product. What works instead is a **permissive proxy**: any property is another callable object, `load`/`sync` are recorded no-ops, and the assertions are about the calls that were made rather than about Excel's semantics. `support/fake-office-run.mjs` is that double; `test/verb-sweep.test.mjs` drives all 150 verbs eight ways with it and took the adapters from a fifth of their lines to most of them.

```text
adapter.execute({verb, args})
        │
        ▼
   Excel.run(ctx => …)  ──▶  officeGlobal("Excel")      one per test, globalThis.Excel
                                 │
                                 ▼
                          ctx.workbook.worksheets.getItem("Sheet1").getRange("A1:B2").load(…)
                                 │                    └─ every step is another proxy
                                 ▼
                        calls: [{path:"…worksheets.getItem", args:["Sheet1"]}, {path:"…load", args:[…]}, …]
```

## Four traps, each one a hang or a false pass

- **A proxy must not look like a promise.** `get` must return `undefined` for `then`, `catch` and `finally`, or `await` tries to resolve the object and recurses forever.
- **A function is also an object.** `x.workbook` and `x.getRange("A1")` have to be the same shape, so the proxy is over a function target with both a `get` trap and an `apply` trap. Returning a plain closure from `get` breaks every `ctx.workbook.worksheets` chain.
- **Writes need a `set` trap.** Office objects are assigned to (`table.name = "…"`, `range.formulas = [...]`); without one, a write throws *inside* the double and looks like an adapter bug.
- **The empty document is half the branches.** `officeGlobal(api, { empty: true })` gives `items: []`, `isNullObject: true`, `rowCount: 0`. Every "there is nothing there" path — no sheet, no slide, no table — is unreachable without it.

## What the sweep asserts

One promise per verb: it runs, or it refuses with a `HostError` in `CODES`. Not "it succeeds" — a refusal is often right (`excel.create_chart` with a bad `chart_type`, a pie with two series). The sweep is what caught `excel.fill_down` throwing a bare `Error` for a missing address, which no fixture would have found.

Arguments are synthesised from the catalogue's own `parameters` schema (`sampleArgs`, plus `sampleVariants` for the other side of each enum and boolean), so a new verb is swept the moment it is declared — there is no fixture to forget.
