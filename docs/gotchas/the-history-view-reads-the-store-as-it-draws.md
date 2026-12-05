---
title: "The history view reads the store as it draws, and the save lands whenever it lands"
kind: "gotcha"
summary: "The pane saves a conversation as the turn ends and the history view reads the store as it draws — with no ordering between them, a scenario needs a deliberate pause, not a waitFor that races."
tags: [pane, history, async, testing, gotcha]
created: "2026-12-05T17:16:25.672Z"
updated: "2026-12-05T17:16:25.672Z"
---
The history view reads its list from the store as it draws, and the pane saves the conversation only as the turn ends — two async chains with no ordering between them. A scenario that clicks the history button the moment the answer appears sees an empty list and then waits out the harness's fifteen seconds. The fix is a deliberate pause, not a cleverer `waitFor`.

```text
turn ends ──▶ historyStore.save(rec)  ──▶ refreshSavedHistory() ──▶ button reads "↺ 1"
                                                                    │
                        clicking the history button ─────────────────┘  before this → empty list
```

## What the scenario does

```js
await settled(document);
await new Promise((resolve) => setTimeout(resolve, 400));   // let the save land
historyButton.click();
await waitFor(() => app().dataset.view === "history", "the history view");
await new Promise((resolve) => setTimeout(resolve, 600));   // let the view read the store
const rows = document.querySelectorAll("button").filter((b) => b.textContent === "Open");
assert.equal(rows.length, 1);
```

## Why a pause is the honest choice

A `waitFor` here would have to guess which of the two chains completes first, and a condition that is true too early passes silently with nothing asserted. A fixed pause whose length is justified in the comment is a statement about the product's ordering: *the save is not awaited before the view opens*.

The same run took `src/ui/app.js` from 80.3% to 86.5% — the history list, the row's own Open handler and all of `loadConversationIntoState`.
