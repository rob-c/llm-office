---
title: "A test file that passes alone and fails in the suite is telling you about a crash, not an order"
kind: "gotcha"
summary: "Their committed tree ran 15 red only in a full run: `config show` dereferenced a null Pages URL on any fresh clone. Run the file alone, fix the null, then measure."
tags: [testing, config, null, coverage, gotcha]
created: "2026-12-05T16:29:21.292Z"
updated: "2026-12-05T16:29:21.292Z"
---
A test suite can be green file-by-file and red as a whole. On `3bc0c22`, `node --test test/config-tool.test.mjs` passed 50/50 while the full run reported 15 failures — all of them the same crash, reached only when a *different* test had already run. The root cause was a null dereference that any fresh clone hits, so the file alone depended on state the suite supplied.

```text
scripts/config.mjs
  resolveOrigin()  → defaultPagesUrl({env}).url
                     defaultPagesUrl answers null on a fresh clone (no homepage, no env, no Pages remote)
                     → TypeError: Cannot read properties of null (reading 'url')
  main()           → that TypeError became `error: Cannot read properties of null` and exit 1
```

## What to do about it

1. Run the failing file **alone** before believing a full-run failure. If it passes alone, the failure is an environment or ordering effect, and the message names the crash — `npm run coverage` hides it behind a count.
2. Fix the null, not the test: `.url` off a `null` discovery is a bug on every machine without a Pages URL, and `show`/`path` should answer without one ("where my config file is" does not depend on knowing my Pages address).
3. Then re-measure. On this tree the fix took the suite from 2367 tests / 15 failing to 2367 / 0, and coverage from 64.49% to 65.00% lines with no new tests.

## Why it mattered here

Those 15 red tests were committed, so every coverage number taken on that tree was taken on a red suite — and a red suite makes a coverage percentage meaningless, because the failures may be skipping exactly the assertions that reveal uncovered behaviour.
