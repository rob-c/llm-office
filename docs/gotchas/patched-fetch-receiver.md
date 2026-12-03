---
title: "A patched window.fetch must call the native fetch bound to the window"
kind: "gotcha"
summary: "When wrapping window.fetch, call the captured original with .bind(window) or a browser throws \"Illegal invocation\" while every Node test passes; test with a fake fetch that checks `this`."
tags: [fetch, guard, browser, node-test-gap]
created: "2026-12-03T00:18:08.789Z"
updated: "2026-12-03T00:18:08.789Z"
---
In a browser, `window.fetch` throws `TypeError: Failed to execute 'fetch' on 'Window': Illegal invocation` when it is called without the window as its receiver. Node's `fetch` does not care, so a guard that does `originalFetch(input, init)` passes every unit test and fails the moment the page runs.

`src/core/guard.js` therefore binds once, when it patches a window: `cell.originals.fetch = target.fetch.bind(target)`.

```text
   page code ──▶ window.fetch (guard wrapper, arrow fn)
                     │  cell.originals.guardFetch(input, init)
                     ▼
             classify origin ──refused──▶ TypeError, no request
                     │ allowed
                     ▼
        cell.originals.fetch  <-- must be .bind(window)
                     │            (bare call = "Illegal invocation")
                     ▼
             native fetch ──▶ the configured LLM origin
```

## How it was found, and the test that now holds it

Not by a test: by loading the built bundle in Chromium and sending one message (the pane said "Could not reach the model server"). The regression test is `test/guard.test.mjs` → "the window's own fetch is called with the window as its receiver": a fake window whose `fetch` throws unless `this === window`. Verified failing without the bind, passing with it.

Any patch of a native method called back as a bare function has the same hazard. XHR, WebSocket and `sendBeacon` are called as methods here, so they were fine; fetch was not.

## How to check in future

Run the built page in a real engine before believing a green suite: `npm run build`, serve `dist/`, open it, send one turn to a local stub. The suite cannot see receiver binding, DOM behaviour, or CSP.
