---
title: "The coverage gate is three numbers, and a single file is measured with one flag"
kind: "discovery"
summary: "The gate is three numbers at 100 from `npm run coverage`; measure one file with `--test-coverage-include='src/ui/app.js' --test-coverage-include-all`, whole suite or one test file."
tags: [coverage, commands, gate, discovery]
created: "2026-12-05T17:40:43.235Z"
updated: "2026-12-05T17:40:43.235Z"
---
Coverage here is three gated numbers — lines, branches and functions — from Node's own V8 coverage. `npm run coverage` adds `--test-coverage-include='src/**' --test-coverage-include='scripts/**' --test-coverage-include-all`, so a file nothing imports counts as 0% rather than being invisible, and gates all three at 100. `support/` is deliberately outside the include: it is test scaffolding, and testing the fakes proves nothing about the pane.

```text
npm run coverage                                  the gate: 3 numbers at 100
  └─ node --test --experimental-test-coverage
       --test-coverage-include='src/**' --test-coverage-include='scripts/**'
       --test-coverage-include-all                 unimported files count as 0%

one file, whole suite      --test-coverage-include='src/ui/app.js' --test-coverage-include-all
one file, one test file    … --test-coverage-include-all test/app-pane.test.mjs    (9s not 30s)
```

## Reading the output

The last column of each row is the uncovered line ranges. The single-file form and the whole-suite form report the same ranges for a file exercised by only one test, so use the single-file form while working and the gate before committing.

## Where this tree stands

`src/ui/app.js` is the only file short of the gate: `src/core` and `src/hosts` are at or near 100, with `agent.js` and `context.js` at 100. The pane stands at 89% of its ~3,700 lines, measured by the scenarios under `support/pane/`.
