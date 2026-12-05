---
title: "TESTFINDINGS.md is the work list, and it is untracked"
kind: "discovery"
summary: "TESTFINDINGS.md at the repo root is the work list and is untracked in this checkout — findings are claim + reproduction + source + fix, and an entry is deleted when the fix lands."
tags: [testfindings, docs, workflow, discovery]
created: "2026-12-05T18:01:05.003Z"
updated: "2026-12-05T18:01:05.003Z"
---
`TESTFINDINGS.md` at the repository root is the project's work list — a behavioural claim with a reproduction, a source location and a fix sketch — and in this checkout it is **untracked**: `git status --short TESTFINDINGS.md` prints `?? TESTFINDINGS.md`. A fresh clone does not have it, and anyone who edits it must remember it is not in git until somebody commits it.

```text
TESTFINDINGS.md  (repo root, untracked, 184 lines)
 ├ Fixed since this list was written   F1-F16 as a Was | Now table
 ├ Coverage gaps                       which modules no test reaches, and why
 ├ Found while driving the pane        D1-D4 product defects, H1-H6 harness gaps
 ├ Adding the regression test           which file owns the module, assert the message
 ├ Deliberate behaviour                 do not "fix" these
 └ footer                              delete an entry when its reproduction passes
```

## Its rules, as the document states them

- A finding is a claim plus a reproduction runnable in ten seconds; without one it is not a finding.
- When a fix lands, re-run the reproduction and **delete the entry** — a stale entry is worse than none.
- Say which tree a finding is true of: `live in main` versus `fixed on <branch>`.
- Assert the message, not just the code: fixed means the model can repair from the sentence.

## What this session added

D1-D4 (the `config show` null deref, `replaceChildren(…, null)` printing "null", an unreadable pasted file killing the pane, `captureInverse` throwing an uncoded Error) and H1-H6 (attribute selectors, window events, Office `document.settings`, `classList.toggle` ignoring `force`, the absent clipboard/FileReader, `prepend("string")`).
