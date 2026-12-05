---
title: "A verb's refusal is a HostError with a code, never a bare Error"
kind: "rule"
summary: "Every adapter refusal must be a HostError with a CODES code — wrap the verb call in execute() with asHostError, and let test/verb-sweep.test.mjs hold you to it."
tags: [adapters, errors, hosterror, sweep, rule]
created: "2026-12-03T22:45:07.534Z"
updated: "2026-12-03T22:45:07.534Z"
---
Every refusal that comes out of a host adapter is a `HostError` with a code from `CODES`, never a bare `Error`. The code is what the model repairs against and what the pane turns into one sentence; a bare `Error` reaches the chat as prose with nothing to act on.

```text
model calls a verb
      │
      ▼
adapter.execute({verb, args})
      ├─ refuseExternalWrite()  → HostError(POLICY…)      already coded, not re-wrapped
      ├─ await fn(args)         → HostError(INVALID…)     thrown by the verb itself
      │        └─ catch → asHostError(error)              a bare Error becomes CODE.API
      ▼
   result | HostError(code)  ──▶  describeTurnError() gives the pane a title, body, next step
                              └──▶  the model gets `code` and repairs
```

All three adapters wrap their verb call at the boundary, because `execute()` is where an adapter meets the rest of the system and `asHostError()` is the function written for that seam. `excel.fill_down` with no `address` used to throw `Error: undefined is not a cell address like B2` — true, useless, uncoded. It now throws `HostError(INVALID_ARGUMENT, …)`.

## Where the wrap goes

```js
// src/hosts/<host>/index.js — inside execute(), around the verb call only
try {
  result = await fn(args);
} catch (error) {
  throw asHostError(error);   // a host error passes through unchanged; anything else gets CODES.API
} finally {
  if (!reads) unsettled = true;
}
```

Keep it *inside* `execute`, after the policy and external-reference checks: those already throw `HostError` and must not be re-wrapped, and a refused change must not be recorded as a host failure.

## How it is enforced, and what a new verb should do

`test/verb-sweep.test.mjs` asserts, for all 150 verbs across three argument sets each, that the outcome is a result or a `HostError` whose code is in `CODES`; adding a verb that throws anything else fails the sweep — which is how the `fill_down` defect was found. Validate in the verb and throw `new HostError(CODES.INVALID, "…")` yourself, with a message that says the shape you wanted (`a chart needs categories: the labels along the axis`). `asHostError` is the safety net, not the plan.
