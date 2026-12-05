---
title: "The coverage map follows imports, not spawned processes"
kind: "gotcha"
summary: "The coverage map walks static imports only, so a test that spawns child processes looks like it reaches nothing — import the harness in the spawning test and empty NOT_REACHED; both pass."
tags: [coverage, map, pane, imports, gotcha]
created: "2026-12-05T16:03:22.980Z"
updated: "2026-12-05T16:03:22.980Z"
---
The coverage map in `test/coverage-map.test.mjs` walks the *static* import graph out of `test/*.mjs` to decide whether a source file is reached. A test that spawns its work as child processes imports nothing from the code it exercises, so `src/ui/app.js` looked unreachable even while the pane scenarios were measuring it at 83.72% — and an exemption entry made that look deliberate. Importing the harness fixed both: `NOT_REACHED` is now empty.

```text
test/app-pane.test.mjs ──spawn──▶ support/pane/*.mjs  (one process each)
        │ import                              │ import
        ▼                                    ▼
support/pane/harness.mjs ──────────────────▶ src/ui/app.js
        (static edge the map can follow)
```

## The two-lines-and-a-test shape

1. Empty the exemption: `const NOT_REACHED = {};` — the map then asserts *every* file under `src/` is reached.
2. Give the map an edge to follow: `import "../support/pane/harness.mjs";` in the test that spawns the scenarios.
3. `node --test test/coverage-map.test.mjs` → 8 pass. Coverage of `app.js` does not change; only the claim does.

## Why it matters

An exemption is a claim, and this one was false: it said the pane "needs a document and Office.js" when the harness supplies a document and a permissive Office double. A map that is satisfied by a stale entry is worse than no map, because it reads like diligence.
