---
title: "A pane scenario hangs unless it ends with process.exit(0)"
kind: "gotcha"
summary: "A `support/pane/*.mjs` scenario never exits on its own — the pane's 5 s yolo ticker and 200 ms bubble timer keep the loop alive, so every scenario ends with `process.exit(0)` after its assertions."
tags: [testing, app-js, scenarios, timers, harness, gotcha]
created: "2026-12-03T22:01:49.637Z"
updated: "2026-12-03T22:01:49.637Z"
---
The scenarios under `support/pane/` each run as a whole process, and the pane starts timers a browser page keeps for its lifetime: a 5 s yolo ticker (`setInterval`) and a 200 ms live-timer interval inside every open assistant bubble. A scenario that finishes its assertions still never exits, because those intervals keep the event loop alive — it looks like a hang and the runner kills it at its timeout.

```text
support/pane/chat.mjs
   openPage() → startPane() → drive the DOM → assertions
        │
        ├── pane starts setInterval(5 s) and setInterval(200 ms)
        │        └── event loop stays non-empty  →  process never exits  →  killed at 120 s
        └── process.exit(0)  after the last assertion  →  clean exit code 0
```

Every scenario therefore ends with an explicit exit, after its assertions:

```js
await stub.close();
// The pane keeps its tickers running, as a page does; this process is done.
process.exit(0);
```

A failing assertion still exits non-zero: an uncaught assertion kills the process before that line runs.

## The other harness facts a new scenario needs

- `support/pane/harness.mjs` gives `openPage({ settings, Office, location, storage })` and `startPane(document)`, which imports `../../src/ui/app.js` and waits for the first view. Nothing else may import `app.js`: it reads `localStorage` and patches `globalThis` at import time, so a second import returns the cached module.
- `startStatusServer(status, { body })` and `startHeldChat()` live in `support/stub-server.mjs`, not the harness, because `test/bundle.test.mjs` asserts that the only files in the repository that bind a socket are `scripts/serve.mjs` and `support/stub-server.mjs` — a doc that writes the call out literally is counted as one of them.
- `test/app-pane.test.mjs` runs each scenario and asserts that every file in `support/pane/` appears in its `CASES` list, so a new one cannot be left out. Coverage from those children merges into the main report: Node passes `NODE_V8_COVERAGE` down the process tree.
