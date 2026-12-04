---
title: "A fixture is silently inert when the double answers from its defaults first"
kind: "gotcha"
summary: "In a test double, the fixture's own text/values/formulas must be answered before the generic defaults or the fixture is silently inert — it cost three turns of \"the fixture did not help\"."
tags: [testing, double, fixtures, coverage, gotcha]
created: "2026-12-04T05:37:48.526Z"
updated: "2026-12-04T05:37:48.526Z"
---
A test double has an ordering rule nobody writes down: **what the fixture says comes before what the double says by default.** `support/fake-office-run.mjs` answered `text`, `values`, `formulas` and `rowCount` from its generic defaults *before* consulting the `scalars` passed to `officeGlobal`, so every shaped fixture that named one of those was silently inert. A Word document still read "some text"; a range still held `a/b/c/d`; and `excel.goal_seek` was told its cell held no formula whatever the test asked for. Three turns of "the fixture did not help" were this one `if` in the wrong place.

```text
get(proxy, key)
   ├─ fixture overrides first        →  values: [[0]]  formulas: [["=A1*2"]]  text: "Heading 1"
   └─ then the generic defaults      →  values: [["a","b"],["c","d"]]  text: "some text"
```

Moving the override check above the defaults took `excel/extra.js` from 88% to 91% with no test change, and `goal_seek` converges through its own bisection once `_evaluate` makes a read a function of the last write:

```js
officeGlobal("Excel", { scalars: { formulas: [["=A1*2"]], _evaluate: (x) => x * x } });
// goal_seek: write x to A1, calculate, read B1 — with _evaluate the "answer" is x², so
// bisection has something to converge on.
```

## The general form

Any double — DOM, storage, HTTP client — has three layers of answer: the fixture's, the double's defaults, and "another object". The fixture must win, always, and a test that finds a fixture "having no effect" should check that order before writing another fixture. The symptom is not an error: it is a value that is always the same, whatever the test says.

## The tell

If two fixtures that differ only in one field produce identical behaviour, the double is not reading the fixture. Print the field directly (`console.log(range.values)`) rather than through the code under test.
