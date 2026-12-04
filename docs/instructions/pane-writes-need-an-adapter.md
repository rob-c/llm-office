---
title: "To test the pane's review and undo code, give the scenario an adapter"
kind: "instruction"
summary: "The pane's review, apply, undo, redo and mode code is unreachable without an adapter: a `support/pane/` scenario that installs `officeGlobal()` takes app.js from 58% to 73% lines."
tags: [testing, app-js, adapters, scenarios, coverage, instruction]
created: "2026-12-04T00:10:27.539Z"
updated: "2026-12-04T00:10:27.539Z"
---
Most of `src/ui/app.js` does not exist until an adapter does. The review card, the diff preview, Apply and Discard, the undo bar, redo, restore points, the mode bar's effect on a tool call — every one of them asks `state.adapter` first, so a scenario with **no** Office global (which is what `support/pane/settings.mjs` and `chat.mjs` are) covers the shell and the chat, and then stops at about 58% of the file. The jump to 73% came from one scenario that installs the permissive Office double and lets the pane write.

```text
support/pane/settings.mjs, chat.mjs          no Office  →  shell, chat, settings, network   58%
support/pane/office-writes.mjs               adapter    →  + review, diff, apply, discard,
                                                              undo, redo, restore, mode bar  73%
        └── globalThis.Excel = officeGlobal("Excel")   ← the two lines that unlock the rest
```

```js
// support/pane/office-writes.mjs
import { officeGlobal } from "../fake-office-run.mjs";
globalThis.Excel = officeGlobal("Excel");

openPage({
  settings: { …, toolsEnabled: true, allowWrites: true },
  Office: { context: { host: "excel", document: {}, requirements: { isSetSupported: () => true } },
            CoercionType: { Text: "text" },
            onReady: (cb) => cb({ host: "excel" }) },
});
```

## What that scenario reaches, and how to drive it

- **Auto is the default mode when edits are allowed** (`effectiveMode()` returns `yolo` unless the user chose otherwise), so the first write applies at once and the undo bar shows `1 applied`. `Undo` runs the inverse back through the adapter — assert on `excel.calls.filter((call) => call.write).length`, the record of every assignment the adapter made.
- **Review** (a `#mode-bar` button, text from `MODE_SHORT`, so `mode("Review").click()`) makes the same write wait in a `.review-item` with `#apply-all-btn`. A **destructive** change stays locked until the word DELETE is typed, which is why applying the wrong change in a scenario hangs on a card that will not go away.
- **Discard** empties `changeset.pending`; **Read** refuses the tool call outright — and the model still answers, so assert "nothing was written", not "an error was shown".

## The double needed one real fix first

An ordinary range reports `hasSpill: false`; a proxy that answers every property looks exactly like a spilled array formula, and `excel.write_range` refused every write with "A1:B2 is filled by the array formula in A1:B2" — the adapter being right about a document the double misdescribed. `SCALARS` in `support/fake-office-run.mjs` now carries `hasSpill: false, rowIndex: 0, columnIndex: 0`.

**The tell:** if an adapter refuses with a message about the *document's shape* rather than the arguments, the double is wrong, not the verb.
