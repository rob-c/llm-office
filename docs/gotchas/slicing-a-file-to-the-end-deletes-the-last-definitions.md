---
title: "Slicing a file to its end deletes whatever was defined last"
kind: "gotcha"
summary: "A python slice edit that ends at the file end deleted fakeWord/fakePpt from support/fake-hosts.mjs and made three test files fail to load; slice to the next anchor and re-check exports."
tags: [tests, fixtures, editing, python, fake-hosts]
created: "2026-12-05T17:01:56.736Z"
updated: "2026-12-05T17:01:56.736Z"
---
Rewriting one function inside `support/fake-hosts.mjs` with `s[:start] + new + s[end_of_file:]` silently deleted `fakeWord()` and `fakePpt()`, which were defined *after* `fakeExcel()`. Three test files import them, so `npm test` went red with `m.fakeWord is not a function` — and the failure appears as a whole-file failure (`✖ test/word-adapter.test.mjs`), not as a named test, because the module cannot even load.

## How to avoid it

- Slice to the *next* anchor, not to the end of the file: `s[:start] + new + s[s.index(next_marker):]`. A file with several exported fakes has no "tail to replace".
- After any edit to that file, run `node -e 'import("./support/fake-hosts.mjs").then(m => console.log(Object.keys(m)))'` — it is one line and it lists what still exists.
- When a suite run shows `✖ test/<a>.test.mjs` with no `✖ <test name>` under it, suspect the import, not the assertions: `node --test test/word-adapter.test.mjs` prints the real `TypeError` at the top.

```mermaid
flowchart LR
  A["python slice edit<br/>s[:start] + new + s[end:]"] --> B{"end was the<br/>file end?"}
  B -->|yes| C["everything after the<br/>anchor is gone"]
  C --> D["fakeWord / fakePpt deleted"]
  D --> E["3 test files fail to load"]
  B -->|"no, next marker"| F["nothing else disturbed"]
```

## Why it generalises

The same rule applies to any hand-rolled slice edit in this repo — `scripts/build.mjs`, `src/hosts/*/index.js`, and this fixture are all files where "the last definition" is easy to drop. The cheapest guard is the one-line import check, and it costs less than reading the diff.
