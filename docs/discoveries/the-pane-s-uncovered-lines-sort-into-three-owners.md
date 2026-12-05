---
title: "The pane's 405 uncovered lines sort into three owners: harness, scenarios, and code that cannot run"
kind: "discovery"
summary: "Reading all 78 uncovered ranges of src/ui/app.js on main-covered: 121 lines are behind a surface no double models, 257 behind a click or a network answer nobody produces, 27 behind branches that cannot run at all."
tags: [pane, coverage, app-js, harness, scenarios, defensive-branches, discovery]
created: "2026-12-05T17:51:02.000Z"
updated: "2026-12-05T17:51:02.000Z"
---

On branch `main-covered` the pane measures 89.14 % line / 72.24 % branch / 73.33 % funcs against `test/app-pane.test.mjs`, which reports **78 uncovered ranges covering 405 lines**. Opening every range and tracing it to the predicate that owns it splits them cleanly: **121 lines** are behind a browser or host surface no double installs, **257** are behind a click, a keystroke or a server answer no scenario produces, and **27** are in branches nothing in the shipped pane can reach. That split matters because the first group needs `support/fake-dom.mjs` changed, the second needs scenarios, and the third should be argued about rather than chased — and roughly 30 % of the "missing coverage" is the first group.

```text
node --test --experimental-test-coverage \
  --test-coverage-include='src/ui/app.js' --test-coverage-include-all \
  test/app-pane.test.mjs            # 21 pass; the row lists 78 ranges

  group            lines   where the gate lives
  harness/host       121   navigator.clipboard, window.addEventListener,
                           Office.context.document.settings
  scenarios          257   a rendered control, a key, a timer, or a network answer
  cannot run          27   defensive catch/fallback with no producer
```

## The harness group, by gate

- **`Office.context.document.settings`** (`src/core/history.js:596-601`): `3327-3407` (the whole hidden-file-metadata card), `2646-2653` (`persistConversation`'s file write), `3710-3721` (boot-time restore). 101 lines. Every pane double passes `document: {}`.
- **`window.addEventListener`** (`src/ui/app.js:504-506`): `505`. The restore-on-focus branch. The listener can only be registered if the global exists when `subscribeSelectionEvents` runs at boot.
- **`navigator.clipboard` / `document.execCommand`**: `200-212` (the `execCommand` fallback), `2386-2390` (a bubble Copy that succeeds), `2408` (the handoff label that reverts after 1600 ms). 19 lines.

`docs/discoveries/browser-apis-the-pane-uses-that-the-fake-dom-lacks.md` has the full list of missing APIs; what is new here is the *size* of the block behind them and that the Office-settings gap is a **pane double** problem, not a `fake-dom` one.

## The scenario group: the sixteen largest ranges

These are all reachable from the shipped UI; the gate is a control or an answer.

| lines | owner gate | the cheap scenario |
|---|---|---|
| 3280-3300, 3303-3323 | "Export encrypted JSON" (3460), "Copy changelog" (3471) | History with one finished turn, then click each |
| 3256-3275 | "Import JSON" (3464) then a `change` with `files:[…]` | History → Import JSON |
| 3585-3601 | `state.journal.length` when History is drawn (3583) | apply one change, then open History |
| 2750-2760 | `res.stale` (`changeset.js:219-222`: version moved) | queue a card, bump the double's `version()`, Apply |
| 2737-2743 | `preflight` reports stale (`preflight.js:16-53`) | two cards, the first invalidating the second |
| 2961-2966 | `docState.sync()` returns `external` | edit between turns, then send |
| 2258-2267 | the ✎ `.next-chip-edit` button (1767) or Alt+click (1754) | finish a turn, click ✎ on a chip |
| 2499-2508, 3141-3144 | the `retry` event (`agent.js:191`) | a stub that answers 503 past the client's own four retries, then streams |
| 330-339 | the 5000 ms ticker with `yoloArmed` | stay in Auto past one tick (scenarios `process.exit(0)` first) |
| 1079-1087 | a file dropped on `.sync-card` | dispatch `dragover`/`drop`; `composer-keys.mjs:133-143` does it on `.composer` |
| 402-406 | a click on `button.cite[data-anchor]` in an answer | Office frame, answer with `[Sales!A1](excel:Sales!A1)`, click the chip |
| 1625-1628, 2606-2609 | Enter in the ask card's input; Stop with `pendingAsk` set | ask card up, type + Enter, then Stop |
| 1345-1347 | `state.streaming` in `listModels` | ⚙ is not disabled mid-stream (717-728) |
| 3082-3084 | the model calls `meta.lookup_api` | stub issues that tool |
| 418, 440, 464-465 | an empty selection | `excel/index.js:608,624` return `address:""` for a whole column on an empty sheet; Word with a caret and no selection; PowerPoint with nothing selected |

## The group that cannot run

`3195-3211` (`send`'s catch, 17 lines) is the big one: `agent.js:167-188` and `288-291` turn stream errors and tool throws into events, `client.js:198-208` retries before throwing, so the abort and failure branches here duplicate `3161-3173` and cannot be entered. The rest are one- and two-line fallbacks with no producer: `1491` (`beforeCache` only ever holds `"grid"`/`"word"`), `2632-2633` + `2643-2644` (the history store degrades to memory instead of rejecting, `history.js:425,447-460`), `3240-3241` (`toLocaleString` does not throw on a bad string), `533-534` (the three `execute` calls are already caught at 522/525/528), `2778` (`changeset.js:205-211` reports failures as data).

## How to re-derive it

- `grep 'app\.js' /tmp/cov.txt` after redirecting stdout — do **not** pipe `2>&1` into it, the report must keep its own stream.
- For each range, name the predicate before naming the scenario: `isSupported()`, `typeof x === "function"`, `state.streaming`, `event.altKey`, `res.stale`. A gate that is a global means harness; a gate that is `event.*` means a fake-event field (`fake-dom.mjs:247-259` dispatches a plain `{type:"click"}` with no `altKey`); a gate that is `state.*` means a click.
