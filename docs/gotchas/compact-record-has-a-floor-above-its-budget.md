---
title: "`compactRecord` stops at a floor that can be above the budget it was given"
kind: "gotcha"
summary: "compactRecord stops at 4 messages and 2 transcript entries whatever maxBytes says, so one huge exchange can still be ~16 kB; keep trimming or state the floor."
tags: [history, storage, quotas, limits, tests]
created: "2026-12-05T17:24:26.645Z"
updated: "2026-12-05T17:24:26.645Z"
---
`compactRecord` in `src/core/history.js` promises, in its own docstring, to trim a record "so a record fits cleanly within `maxBytes`". Its last two steps stop unconditionally at four messages and two transcript entries, so a record made of a few enormous exchanges stays far over the budget: twelve 4,000-character messages plus six 4,000-character transcript entries compacted with `maxBytes: 100` comes back at ~16,000 bytes. The two stores that call it (IndexedDB, and the hidden document metadata under its ~2 MB ceiling) are the callers whose quota this was supposed to protect.

## How to see it

```bash
cd <repo> && node --input-type=module -e '
import { compactRecord, normaliseRecord } from "./src/core/history.js";
const record = normaliseRecord({
  messages: Array.from({ length: 12 }, () => ({ role: "user", content: "y".repeat(4000) })),
  transcript: Array.from({ length: 6 }, () => ({ kind: "user", text: "x".repeat(4000) })),
});
const out = compactRecord(record, { maxBytes: 100 });
console.log(out.messages.length, out.transcript.length, JSON.stringify(out).length);
'
# 4 2 16000+   — the floor, not the budget
```

## What to do about it

- Keep trimming past the floor: `while (messages.length > 1 && sizeOf(copy) > maxBytes) copy.messages.shift();`, and the same for `transcript`. A record with one message is still a record.
- Or state the floor in the docstring and have the callers check `JSON.stringify(record).length` against their own ceiling before saving. The first is kinder to the caller.
- `test/history-context-properties.test.mjs` pins both halves of this: the per-record property ("under budget, or down to its floor") and one test that asserts the floor is *over* budget — so a fix makes that second test fail, and the claim gets rewritten deliberately rather than quietly.

```mermaid
flowchart LR
  A["record 60 kB"] --> B["normaliseRecord"]
  B --> C["trim tool results"]
  C --> D["trim thinking"]
  D --> E["drop inverse payloads"]
  E --> F["shift messages while > 4"]
  F --> G["shift transcript while > 2"]
  G --> H["stop: 4 messages, 2 entries"]
  H --> I{"≤ maxBytes?"}
  I -->|"usually"| J["fits"]
  I -->|"one huge exchange"| K["~16 kB, over budget"]
```
