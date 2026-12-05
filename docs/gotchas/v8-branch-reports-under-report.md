---
title: "V8's raw block counts under-report, so branch gaps cannot be localised from one run"
kind: "gotcha"
summary: "A block V8 reports as unexecuted may have run in another process: localise coverage gaps by re-running the whole suite, never from one file's raw range dump."
tags: [coverage, v8, node-test, testing, gotcha]
created: "2026-12-03T22:01:14.685Z"
updated: "2026-12-03T22:01:14.685Z"
---
When a file shows less than 100% branch coverage, do not trust a single `NODE_V8_COVERAGE` run to tell you *which* branch. V8 subdivides blocks according to what the optimising compiler did in that process, so a block can be reported `count: 0` in one run and not reported at all in another where it plainly ran. Chasing those phantom blocks costs hours: I "found" the last uncovered branch in `src/ui/app.js` five times and each candidate was already covered.

The reliable procedure is: write the test you believe is missing, then re-measure with the whole suite (`npm run coverage`), which merges every child process Node spawns. Only the merged number is meaningful.

```text
one test file, one process      -> block A reported dead   (V8 chose to subdivide here)
another file, same source       -> block A absent          (optimised differently; it ran)
union across `npm run coverage` -> the truth
```

## Where the number came from

- `--experimental-test-coverage` with `--test-coverage-include-all` counts a source file no test loads as 0%, so the gate cannot be satisfied by never importing a module.
- Node passes `NODE_V8_COVERAGE` down to `spawnSync` children. That is why `src/ui/app.js` reaches 100% while nothing in `test/app-pane.test.mjs` imports it: the scenario processes under `support/pane/` do the covering, and their JSON merges into the same report.
- The `uncovered lines` column is trustworthy; the `branch %` column is a summary of blocks, not of source conditions.

## How to localise a real gap instead

1. Read the file's own conditionals against the tests that touch it. A genuinely untaken arm is usually a *value the production caller never passes* — a state file with the wrong types, a stream with no status, an `onReady` that answers twice, an empty composer.
2. Add that case and re-run `npm run coverage`, not the single file.
3. If the arm is unreachable because the caller guarantees the value (`core/settings.js` normalises every field to a string, `core/sse.js` always sets `args`), delete the fallback and say in a comment who guarantees it. That is cheaper than any ignore comment and leaves less code.

`node /tmp/uncov.mjs <dir> <path-filter> --ranges` style tooling (raw range dumps) is useful for *lines*; for branches it misleads in exactly the way described above.
