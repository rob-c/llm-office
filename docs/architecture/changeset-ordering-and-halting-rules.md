---
title: "A changeset orders by phase, never overtakes the same cells, and halts on the wrong document"
kind: "architecture"
summary: "A changeset orders by phase but never across the same cells, halts the whole set on a wrong or read-only document (not on a bad address), and audits size but never content."
tags: [changeset, ordering, policy, audit, testing, architecture]
created: "2026-12-04T05:50:50.471Z"
updated: "2026-12-04T05:50:50.471Z"
---
`src/core/changeset.js` is the gate between a model's proposal and the document, and it encodes four rules that are worth knowing by name. Two facts tripped up the tests that pin them: importing `core/verbs.js` alone leaves `VERBS` empty (each host's `verbs.js` registers its own by side effect, and `core/catalogue.js` imports all of them), and `completeInverse` is **synchronous** — `executeOne` takes its return value as the inverse without awaiting it.

```text
ordered():  structural → additive → overwrite → [after-writes] → destructive
            …but a change may never overtake another on the same anchor,
            or "clear B2, then write B2" becomes "write, then clear".

applyChangeset():
   documentVersion !== adapter.version()   → stale: nothing applied
   a change fails with MISMATCH/READ_ONLY  → halt: everything after is skipped
   any other failure                       → reported; the rest still run
   a dependency that failed                → that dependant is skipped

audit trail: that a change was made and how big — never what was written
             values [[1,2],[3,4]] → "[2 rows]";  text "…" → "[32 chars]"
```

## Why each rule exists

- **Ordering by phase** keeps a workbook consistent while a batch lands: sheets before cells, deletions last. The same-anchor floor is the exception that matters — "clear this cell, then write it" is one intention, and phase ordering alone would apply the write and then wipe it.
- **Halting on MISMATCH or READ_ONLY** is the difference between "your document changed" and "some of these 20 changes landed in the wrong place". A single bad address is a local failure and must not stop the rest.
- **The audit trail** never records content: a paragraph of somebody's draft used to go into the log 200 characters at a time.

## The two traps for a test author

1. `import "../src/core/catalogue.js"` before touching `VERBS`, or every verb is refused as unknown — which looks like a policy bug and is an import bug.
2. A stub adapter's `completeInverse` must be synchronous. An `async` one stores a Promise where the inverse should be, and the test then compares a Promise to an object.
