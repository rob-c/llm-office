---
title: "Sweep an adapter's whole surface, and give the double a document with a shape"
kind: "instruction"
summary: "Cover adapters by sweeping their whole surface (facts, snapshot, selection, mentionables, probeAdditive, completeInverse, navigate) and by giving the double a shaped document, not just by running every verb."
tags: [testing, coverage, adapters, sweep, officejs, instruction]
created: "2026-12-04T00:14:43.972Z"
updated: "2026-12-04T00:14:43.972Z"
---
Sweeping `adapter.execute()` over every verb is not the same as covering an adapter. Each of the three hosts also exposes `facts()`, `snapshot()`, `selection()`, `mentionables()`, `probeAdditive()`, `completeInverse()`, `navigate()`, `version()`, `bumpVersion()` and `withLock()` — what the pane and the prompt builder ask for *before* any verb — and those blocks stay dark unless they are swept too. Adding them, plus a `scalars` override on the double so a Word document can have a `Heading 1` style and a deck can have titled slides, took `excel/index.js` to 90%, Word to 79% and PowerPoint to 64%.

## Two things a sweep has to drive

```text
adapter.execute({verb, args})        ← the verb sweep: 150 verbs × 3 arg sets × 2 documents
adapter.facts()                      ┐
adapter.snapshot()                   │ the surface the pane asks for before a verb: the map of
adapter.selection()                  │ the document, the selection, what can be @mentioned
adapter.mentionables()               │
adapter.probeAdditive({verb, args})  │ — and completeInverse(), navigate(), withLock()
adapter.version() / bumpVersion()    ┘
```

And the document the double presents matters as much as the calls:

```js
officeGlobal("Word",   { scalars: { style: "Heading 1", text: "Introduction", title: "Report" } })
officeGlobal("PowerPoint", { scalars: { title: "Introduction", shapes: 3, size: 2 } })
officeGlobal("Excel",  { scalars: { name: "Sales", numberFormat: "0.0%" } })
officeGlobal(api, { empty: true })    // the other half: nothing there at all
```

## What each shape buys

- **`empty: true`** (`items: []`, `isNullObject: true`, `rowCount: 0`) is every "there is no sheet, no slide, no table" refusal.
- **`scalars`** is every branch that asks *what kind of thing* is there: a Word heading is recognised by `style.startsWith("Heading")`, an untitled slide by `title === "(untitled)"`, a percentage column by its `numberFormat`.
- **Both, for every verb**, because a verb that takes an optional argument usually has one branch per shape.

## The rule for what to assert

Never "it succeeded". A sweep asserts that the outcome is a value or a `HostError` in `CODES` — a refusal is often the right answer (`excel.create_chart` with a bad type, a pie with two series), and asserting success would force the double to lie.
