---
title: "The undo path parses the same arguments, and it was the one entry point with no code"
kind: "gotcha"
summary: "`captureInverse` was unwrapped in `asHostError`, so `excel.copy_range` threw a bare Error at the pane; ask every write for its undo and accept only an action, nil, or a coded HostError."
tags: [excel, undo, errors, coverage, gotcha]
created: "2026-12-04T12:01:55.070Z"
updated: "2026-12-04T12:01:55.070Z"
---
`captureInverse` was the one adapter entry point not wrapped in `asHostError`, so a change whose arguments would not parse threw a **bare** `Error` at the pane — which has a code for every refusal and no way to show an uncoded one. `excel.copy_range` found it. The general rule: every method the pane calls on an adapter needs the same wrapping, not just `execute`.

```text
adapter.execute(change)        → try { fn(args) } catch { throw asHostError(error) }
adapter.captureInverse(change) → inverse.js parses the same args…  ✗ was unwrapped
```

## The test that finds this class of bug

Ask the pane's own question of every write, and accept only three answers:

```js
const result = await adapter.execute({ verb, args }).catch((e) => e);
const change = { verb, args, result: result instanceof Error ? null : result };
const undo = await adapter.captureInverse(change).catch((e) => e);
if (undo instanceof Error) assert.equal(undo.name, "HostError", `${verb}: bare ${undo.name}`);
if (undo && typeof undo === "object") assert.equal(typeof undo.verb, "string");
```

An action naming a verb, `nil` (nothing to undo), or a coded refusal. Anything else fails. It took `src/hosts/excel/inverse.js` from **49% to 95.6%** lines and 100% functions, and it is the only test in the suite that would have caught the bare Error.

## Why the sweep alone missed it

The sweep asserts "a value or a `HostError` in `CODES`" about `execute` only. The undo path is a second entry point with its own parsing, and a per-verb sweep that stops at `execute` says nothing about it.
