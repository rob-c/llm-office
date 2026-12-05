---
title: "The trim budget floors at 1024 tokens, so a small window trims nothing"
kind: "gotcha"
summary: "`trimForContext` floors its budget at 1024 tokens, so a small-window test with a small history never trims — grow the history past the floor, and target the two \"nothing to do\" fallbacks directly."
tags: [context, trim, testing, coverage, gotcha]
created: "2026-12-05T16:59:17.048Z"
updated: "2026-12-05T16:59:17.048Z"
---
`trimForContext` floors its budget at 1024 tokens whatever window it is given, so a test that passes `contextTokens: 200` and a 289-token history asserts nothing: `Math.max(1024, 200 * 0.7)` is 1024, the history fits, and the trim never runs. Make the history bigger than the floor, not the window smaller. Together with two fallbacks that only fire in odd shapes, this took `src/core/context.js` from 96.9% to 100% of lines.

```text
budget = Math.max(1024, floor(contextTokens * 0.7))
   contextTokens 200  → budget 1024
   history  289 tokens → before <= budget → returned untouched, trimmed: false

The two fallbacks, and the shape that reaches each:
  line 72  trimming helped but there is no head to summarise
           [system(4000 chars), user]                  head = slice(1, 1) = []
  line 80  lastExchangeStart finds no user message
           [system, assistant]                         returns messages.length
```

## What to keep

- **Check the floor before choosing a fixture size.** A constant like `Math.max(1024, …)` makes every small-window test vacuous, and `trimmed: false` looks like the function declining to help rather than the test not asking.
- **A "nothing to do" return is a branch, not an absence.** Both uncovered lines were `return result(...)` fallbacks; each needed one history shape that no other test used.

## The loop trap, again

An `extractActions` that always returns the same block turned the shim path into a **236-second** loop. A scripted collaborator must stop producing what it produced once it has been acted on.
