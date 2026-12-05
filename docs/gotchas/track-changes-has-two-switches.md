---
title: "Track changes has two switches: the document's mode and the pane's flag"
kind: "gotcha"
summary: "In Word, `word.set_track_changes` sets the document's mode while `adapter.setTrackEdits(true)` gates the withTracking wrapper — only the latter makes an edit a tracked one, so a sweep without it never enters the wrapper."
tags: [word, tracked-changes, adapters, testing, gotcha]
created: "2026-12-04T10:45:16.090Z"
updated: "2026-12-04T10:45:16.090Z"
---
Word's tracked-change behaviour has two switches that look like one, and the difference is what made `withTracking` unreachable from the sweep: `word.set_track_changes` is the *document's* mode (a verb the user asks for, `off`/`trackAll`/`trackMineOnly`), while `adapter.setTrackEdits(on)` is the *pane's* decision to make its own text edits as revisions. Only the second makes an edit go through `withTracking`, which turns the document's mode on, runs the edit, and puts the document's own setting back.

```text
pane:  adapter.setTrackEdits(true)          ← the switch that gates withTracking
                                    │
verb:  word.insert_text  ───────────▶  withTracking(edit)
                                          before = document.changeTrackingMode
                                          if before !== "TrackAll": mode = "TrackAll"; sync
                                          edit
                                          finally: mode = before; sync   (errors swallowed here)
```

## What a test has to do

1. `adapter.setTrackEdits(true)` — without it `tracksThis(verb)` is false and the wrapper never runs, however many edit verbs the sweep executes.
2. Assert on the document, not on the result: the adapter wrote `changeTrackingMode` at least once (on for the edit, then back). The **result** carries `tracked: true`, which says the edit was tracked, not that the mode was restored.
3. Drain the calls *after* flipping the switch (`office.calls.length` as a boundary), or earlier calls from the same double make the assertion vacuous.

## The general shape

When two things are called "tracking", check which one gates the code path before writing the test. A document-mode verb and an adapter flag are both plausible names, and the sweep will look like it covers the wrapper while never entering it — the coverage report is the only thing that says so.
