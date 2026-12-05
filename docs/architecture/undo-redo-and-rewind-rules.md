---
title: "Undo newest-first, redo oldest-first, and never half a chain"
kind: "architecture"
summary: "Undo runs newest-first, redo oldest-first, a chain with one non-invertible link is refused whole, and a stored journal keeps the inverse but not the forward change — so undo survives a reopen and redo does not."
tags: [undo, redo, restore, journal, testing, architecture]
created: "2026-12-04T00:24:15.010Z"
updated: "2026-12-04T00:24:15.010Z"
---
Three modules decide how a person takes something back, and each carries a rule that is easy to get wrong in a way nobody can debug from the document afterwards. The rules are worth writing down because a test that only checks "undo worked" would pass while the chain was reversed in the wrong order.

```text
planUndo   newest-first      c1 → c2 → c3   undo applies  c3, c2, c1
planRedo   oldest-first      c1, c2, c3    redo applies  c1, c2, c3

one link without an inverse  →  the whole plan is refused, and that link is named
                               (partially undoing a dependent chain is a wrong document
                                that nobody can explain)
forward operation not kept   →  it came from a stored session, which never carries cell
                                grids: it can be undone after a reopen, not redone
```

## What each module owns

- `core/undo.js` — the journal. `journalEntry(change)` records the inverse **as captured at apply time**, never re-derived; `planUndo` decides which entries a request reverses and refuses the whole plan if any of them cannot be inverted; `planRedo` mirrors it; `journalForStorage` keeps the last N entries, the inverse, and drops `forward` (which holds the grids) so a reopened session can undo but not redo.
- `core/restore.js` — `makeRestorePoint` (the turn, the transcript length, the change ids, the document version) and `planRestore`, which returns the inverses of everything applied *after* the point, newest first, plus the ones it cannot undo. `describeRestore` never says "undo everything" without naming what it cannot.
- `core/restore-flow.js` — applies that plan through the adapter. A **version difference alone is not a reason to refuse**: our own later turns move it too. Only `externalChange` — something edited outside this session — makes the inverses unsafe.

## What a test has to assert beyond "it worked"

- The **order**, by making each inverse distinguishable (`inverse.args.values` carrying its own id) rather than comparing counts.
- The **refusal**, and that nothing was half-applied: `plan.inverseChanges` empty and the offenders named.
- The **stale** flag both ways, and that `restoreToPoint` with `externalChange` touches nothing.
- That `journalForStorage` drops `forward` and keeps `inverse` — the asymmetry is the whole point of "undo after a reopen, no redo".

`applyChangeset` runs a batch inside `adapter.withLock`, so a stub adapter in a test needs `withLock: (fn) => fn()` or `restoreToPoint` throws before it starts.
