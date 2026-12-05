---
title: "A fixture that never reaches the double still passes"
kind: "gotcha"
summary: "`adapterFor({api,host}, fixture)` takes the fixture second — passed as a key of the first object it is silently ignored, the test passes against the default double, and nothing it meant to cover runs."
tags: [testing, fixtures, doubles, coverage, gotcha]
created: "2026-12-05T15:53:24.183Z"
updated: "2026-12-05T15:53:24.183Z"
---
A fixture that never reaches the double is worse than a fixture that refuses: nothing fails, nothing asserts it, and the test passes against the default permissive double while the code the fixture existed to reach never runs. `adapterFor({ api, host }, fixture)` takes the fixture as its **second positional argument**; written as `adapterFor({ api, host, fixture: {...} })` the key is silently ignored.

```text
adapterFor(spec, options)
      │      │
      │      └─ fixture: scalars, _items, _names, _evaluate …   ← the double's answers
      └─ { api: "Excel", host: "excel" }

adapterFor({ api, host }, { scalars: { values: [[1], [5]] } })   ✓ reaches the double
adapterFor({ api, host, fixture: { scalars: { … } } })           ✗ ignored, still passes
```

## How to tell

The giveaway is a test that passes both ways. Print the verb's result once by hand and compare it with what the test believes:

```js
const s = await adapter.execute({ verb: "excel.summarize_column", args: { address: "A1:A5" } });
console.log(JSON.stringify(s));   // {"columns":[{"numeric":{"count":4,"min":1,…}}]}
```

If the hand-run and the assertion disagree about the shape, the fixture is not landing. The measured effect: `excel/extra.js` 90.93% → 93.75% merely by passing the same objects positionally.

## The general rule

A double whose absence is invisible is not a test. Every fixture this suite builds should change at least one answer the test then asserts on — otherwise the test is measuring the default double and calling it the host.
