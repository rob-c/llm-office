---
title: "Branch coverage under node --test counts arms V8 invented, not branches V8 measured"
kind: "gotcha"
summary: "node --test --experimental-test-coverage builds istanbul s/f/b maps from V8 block ranges, so a BRANCH is an arm the converter created (if/else incl. implicit else, ternary, &&/||/??, default params, switch cases) and its count is inferred from the smallest enclosing range — which is why branch % is the least trustworthy of the three numbers and a 100% gate can pass on bad data."
tags: [coverage, node-test, v8, branch-coverage, ci, thresholds]
created: "2026-12-05T00:00:00.000Z"
updated: "2026-12-05T00:00:00.000Z"
---

`package.json` on this branch has `"test": "node --test"` and `"coverage"`:
`node --test --experimental-test-coverage --test-coverage-include='src/**'
--test-coverage-include='scripts/**' --test-coverage-include-all
--test-coverage-lines=100 --test-coverage-branches=100 --test-coverage-functions=100`.
Thresholds are hard failures — "If code coverage does not reach the threshold specified, the process
will exit with code 1" (`nodejs.org/docs/latest-v26.x/api/cli.html`) — so a branch threshold of 100 is a
promise to reach an arm count, not a branch count. Read the two traps below before trusting that number.

## What the three numbers actually are

Node collects V8 precise coverage per test process, converts the ranges into istanbul's shape, and
divides. The commit that added the counters says it literally: `coveredBranchPercent:
toPercentage(branchesCovered, totalBranches)` (`github.com/nodejs/node/commit/23216f1935`).

| metric | built from | what "covered" means |
| --- | --- | --- |
| line % | per-line statement entries (`statementMap` / `s`) | the line's assigned count > 0 |
| function % | `f` map | the function's invocation count > 0 |
| branch % | `b` map (arms) | the arm's inferred count > 0 |

V8 itself has no branches to count: "V8's coverage has no concept of branches, only blocks"
(`github.com/istanbuljs/istanbuljs/issues/273`), and its output is "the collection of interesting source
ranges together with their block counts" (`v8.dev/blog/javascript-code-coverage`). The arm model is
istanbul's, not V8's — "istanbul's whole per-arm model including if with no else, binary-expr, switch,
cond-expr and default-arg" (`github.com/MintPlayer/MintPlayer.Spark/pull/424`).

Arms are created for: `if`/`else if`/`else` (**two arms even when there is no `else`** — the implicit
else is an arm), ternaries (`cond-expr`, 2), `||` / `&&` / `??` (one arm per operand, and short-circuit
means later operands only count when evaluated), default parameters (`default-arg`, 2), and `switch`
cases plus `default`. Optional chaining is **not** in istanbul's core model — "optional-chain and
logical-assignment arms are extensions" (`github.com/fallow-rs/oxc-coverage/pull/321`), and at least one
converter "emits no branch counts for the optional call"
(`github.com/AriPerkkio/ast-v8-to-istanbul/issues/230`).

## Arms have no counters, so their counts are guesses

This is the whole gotcha. "An if body, a switch case, a binary-expr operand and a default-arg value get
the count of the smallest range that contains the arm", and "V8 removes a block range when its count
equals the count of the parent range" (`github.com/fallow-rs/oxc-coverage/pull/319`); Node's merge fix
phrases the same invariant as "V8 omits a nested block when its count equals its parent"
(`github.com/nodejs/node/pull/66873`).

A missing range therefore means *same count as the enclosing block*, not *never ran*. Every "branch
coverage is weird" report downstream of that: implicit-else counts going **negative** after a
conditional `await` (`github.com/AriPerkkio/ast-v8-to-istanbul/issues/207`,
`github.com/vitest-dev/vitest/issues/11690`), an always-taken braced `if` without `else` reported as
`then=0/else=N` (`github.com/miaskiewicz/turbo-test/issues/40`), and 100% branch coverage coexisting with
48 never-executed blocks because "that metric (v8-to-istanbul via node:test) does not create branch
entries" for them (`github.com/edseabolt/turnstile/issues/60`).

## The three cases people ask about at review time

- **A module-level side effect is not a branch.** It is top-level statements → lines, plus the module
  wrapper as a function. It lowers line % and nothing else. (`src/core/apiIndex.js`'s module-level cache
  is exactly the shape that stays invisible here.)
- **An unreachable `default:` arm is an uncovered branch**, and its body is uncovered lines too.
- **A defensive `catch` that cannot fire is not a branch.** No `catch` type exists in istanbul's per-arm
  model, so it surfaces in the **line** column — branch % can read 100 while the catch is untested.

## Two traps that make a 100% gate lie

1. **An empty report reads as 100%.** With zero deliverables `toPercentage(0, 0) = 100`, so a mistyped
   `--test-coverage-include` glob or a dead child process exits green against a 100 threshold
   (`github.com/lifeodyssey/animichi/issues/1766`). Assert the report is non-empty and contains the files
   you expected before trusting any number.
2. **Merging across processes understates coverage.** "The merge can drop zero ranges but never invents
   one, so the error always overstates coverage and thresholds pass", i.e. merging "drops never-run
   blocks, so coverage gates pass" (`github.com/nodejs/node/issues/66860`, fix proposed in
   `github.com/nodejs/node/pull/66873`; a sibling bug reported functions that ran as never run,
   `github.com/nodejs/node/pull/67146`). `node --test` runs each test file in its own process
   (`docs/instructions/adding-a-test.md`), so this repo is precisely that shape. Whether Node 26 ships
   the fix is unverified as of this note.

## Ignoring a line, when a branch really is unreachable

Node documents its own spelling, with a count: "Coverage can also be disabled for a specified number of
lines. After the specified number of lines, coverage will be automatically reenabled. If the number of
lines is not explicitly provided, a single line is ignored" (`nodejs.org/api/test.html`) — so
`/* node:coverage ignore next */` and `/* node:coverage ignore next 3 */`.

`/* c8 ignore next */` belongs to the *converter*, not the runtime — "To ignore lines, use the special
comment /* c8 ignore next */" (`github.com/istanbuljs/v8-to-istanbul` README) — and a migration note
shows `/* v8 ignore next */` having to become `/* node:coverage ignore next */` when moving onto
built-in coverage (`github.com/Huldoser/eslint-plugin-test-governance/pull/28`). Assume **c8/v8 spellings
are inert under `node --test`** until measured; three other tools' docs claim the prefixes are
interchangeable, so it is worth one 10-line experiment rather than an argument. Note `ignore next` covers
one line: "over a three-line function, /* c8 ignore next */ left the body uncovered; use /* c8 ignore
next 3 */ or start / stop" (`supercov.com/blog/istanbul-ignore-c8-ignore`).

## What to gate instead of 100/100/100

100 line and 100 function is honest in this repo — one file per module, fakes for every host, so an
unexecuted line is a missing test. 100 **branch** is not the same thing: the last few arms are either
genuinely unreachable (host feature detection, `typeof window === 'undefined'` SSR guards, `try/catch`
around host calls, exhaustive-switch `default:`) or artefacts of range inference that can flip on a Node
patch release. Reaching 100 means writing tests for impossible states or annotating them away, and either
one turns the gate into a claim about the annotations. The last percent is also the expensive part:
"the cost increases exponentially and the return on investment diminishes exponentially with those last
bits of coverage" (`news.ycombinator.com/item?id=36574221`), and passing it does not buy detection —
"his test suite has gaps and lets through invalid behaviour, despite the complete branch coverage"
(`entropicthoughts.com/killed-any-mutants-recently`).

Practical shape: `--test-coverage-include` scoped to `src/core` and `src/hosts`, 100 lines + 100 functions
there, branch at 90–95 with a per-file ratchet, `src/ui/**` out of the percentage gate (covered instead by
fake-host tests through `support/fake-hosts.mjs`), plus the existing `test/coverage-map.test.mjs`
import-reachability guard asserted first so the files you gate on are known to be loaded at all.

## Provenance caveat

The quotes above came from search-result snippets attributed to those URLs, not from page text fetched
and re-read; Node 26's `lib/internal/test_runner/coverage.js` was not opened. Before a gate is designed on
the back of this note, confirm two things directly: which arm types Node 26's converter creates (and
whether it parses c8 ignore hints at all), and whether the cross-process merge bug on the 26.x line is
fixed.
