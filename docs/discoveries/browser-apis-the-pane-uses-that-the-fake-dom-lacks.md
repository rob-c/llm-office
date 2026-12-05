---
title: "Six browser APIs src/ui/app.js needs that support/fake-dom.mjs does not provide"
kind: "discovery"
summary: "execCommand, navigator.clipboard, FileReader, input.files, a picker-opening click() and window.addEventListener are absent from the fake DOM; only four gaps are hard walls, the rest a scenario installs itself — and two of them are already covered that way."
tags: [pane, harness, fake-dom, clipboard, filereader, office-settings, coverage, discovery]
created: "2026-12-05T18:40:00.000Z"
updated: "2026-12-05T19:05:00.000Z"
---

`src/ui/app.js` calls six browser APIs that `support/fake-dom.mjs` does not implement. The code behind them is not dead — it runs in a real task pane — but the double never installs the global, so a guard like `navigator.clipboard?.writeText` reads false or a `TypeError` is swallowed by the surrounding `try`. What took a second pass to get right is that most of these are **not** walls: a scenario can install the API in three lines, and two scenarios already do. Distinguish the two cases before planning work, or you will "fix the harness" for branches that are merely unvisited.

```text
npm run coverage
node --test --experimental-test-coverage --test-coverage-include='src/ui/app.js' \
          --test-coverage-include-all test/app-pane.test.mjs      (9 s, 21 scenarios → 89 % of ~3,700 lines)
```

(Flags and reading the report: `docs/discoveries/the-coverage-gate-and-how-to-measure-one-file.md`.)

## Hard walls — nothing in the harness can reach the code

| missing | app.js | what stays dark |
|---|---|---|
| attribute selectors (`[data-anchor]`, also `>`, `+`, `~`, `:pseudo`) | 401 | `matchesSimple` (`fake-dom.mjs:375-382`) knows `#id`, `.class`, `tag` and whitespace descendants only, so `querySelectorAll("button.cite[data-anchor], button.citation[data-anchor]")` returns `[]` and the citation wiring at 402-406 — including `state.adapter.navigate(anchor)` — never runs. `support/pane/insights.mjs:64-70` "follows a citation" by clicking a button no listener is attached to, then asserts `ok(true)`. |
| a `window` `EventTarget` | 509-511 | `installBrowser()` sets `globalThis.window = globalThis`, and Node's global has no `addEventListener`, so the `?.` call is skipped and the focus listener is never registered. `insights.mjs:87` patches `globalThis.addEventListener` *after* `startPane` (line 41) — too late, so its focus test asserts nothing. |
| `Office.context.document.settings.{get,set,saveAsync,refreshAsync}` | 2645-2653, 3710-3721 | every scenario passes `document: {}` (`office-history.mjs:40`, `insights.mjs:31`, …), so `docMetaStore.isSupported()` (`src/core/history.js:600`) is false everywhere: the hidden-in-the-document saver, the boot restore and `state.fileMetaPresent/Locked` never run. `saveAsync` is callback-style (`history.js:583`), not a promise. |

## Absent but installable — a scenario, not the double, decides

| missing | app.js | who already installs it |
|---|---|---|
| `document.execCommand("copy")` | 207, 1007, 3314 | `config-io.mjs:96` (`document.execCommand = () => execCommandAnswer`), which drives the settings-screen fallback both ways. The bubble fallback (200-209) stays cold because `outlook.mjs:65-82` gives the page a *working* clipboard, so `copyTextSafe` returns at 196. |
| `navigator.clipboard.writeText` / `.readText` | 195-196, 992-993, 1029-1030, 3305-3306 | `config-io.mjs:37/94/105` and `outlook.mjs:65`. **Every guarded line is already covered** — write success at 196 and 993, read at 1030, refusal at 199/1039. The cost is three duplicated, drifting shims, not dark lines. (`copyChangelog` 3303-3323 is cold because nobody opens the changelog panel, not because of the clipboard.) |
| `FileReader` | 2298-2301 | `composer-keys.mjs:85-93` and again at 120-125 for the failure arm. Without one, a pasted image throws a `ReferenceError` *inside* the per-file `try` and always reads as "could not be read". |
| `HTMLInputElement.files` | 957, 1881, 3256 | not a `FakeElement` member, but plain assignment works: `attach.files = [file]; attach.dispatchEvent({ type: "change", target: attach })` (`office-history.mjs:110-111`), or a fabricated target (`config-io.mjs:120-124`). |
| `input.click()` opening a picker | 1104 | nothing — `click()` only dispatches a click event, so "Import JSON" is a dead end and the hidden input's `change` must be dispatched by hand. |
| a controllable clock | 329-339 (5 s `setInterval`) | nothing, but there is a precedent: `office-timeout.mjs:19-22` wraps `setTimeout` to collapse only the 5000 ms wait. The same trick on `setInterval` reaches the yolo ticker in milliseconds. |

`Blob`, `URL.createObjectURL`/`revokeObjectURL`, `File`, `crypto`, `AbortController` and canvas `getContext("2d")` are **not** gaps — Node 26 has all of them, so `downloadConfig` (1051-1059) is already covered — `config-io.mjs:128-139` clicks Export JSON twice, with and without `createObjectURL`. Only the *history archive* Export (3557-3558 → `downloadArchive`, 3280-3300) and the changelog copy (3303-3323) stay cold, because no scenario opens those panels and clicks their buttons. `config-io.mjs:133-139` overrides `createObjectURL` only to test the refusal.

## How to list the gaps yourself

Enumerate the members the module touches and diff them against what the double answers. A fake element and a fake document answer different questions, so probe both:

```js
// in the repo root, so the relative import resolves
import { readFileSync } from "node:fs";
import { installBrowser } from "./support/fake-dom.mjs";
const src = readFileSync("src/ui/app.js", "utf8");
const used = new Set([...src.matchAll(/\.([a-zA-Z_$][a-zA-Z0-9_$]*)/g)].map((m) => m[1]));
const { document } = installBrowser({});
const el = document.createElement("div");
console.log([...used].filter((n) => !(n in el)).sort().join(" "));       // FakeElement
console.log([...used].filter((n) => !(n in document)).sort().join(" ")); // document
```

The output is noisy — every `state.*` field is in it — so read it looking for *browser* names (`execCommand`, `files`, `clipboardData`, `readAsDataURL`, `writeText`) and ignore what belongs to a plain object. Then the globals: `["navigator","FileReader","Office"].filter((k) => !(k in globalThis))` reports `FileReader` and `Office` on a bare Node process.

## Two silent divergences worth knowing while you are in there

- **`classList.toggle(name, force)` ignores `force` and flips on every call** (`fake-dom.mjs:110`). `app.js:481` writes `pill.classList.toggle("off", !state.liveSelection.active)`, so under test the pill's muted class depends on how many times it was re-rendered, not on the selection: `toggle("off", true)` twice yields `true` then `false`. Assert on what renders, not on that class.
- **`innerHTML` returns the last assigned string, and otherwise only text children**, because `FakeElement` has no `outerHTML` (`fake-dom.mjs:206`). A node built with `h()` reports its text and no tags; a node that got markdown and then had a child appended reports the stale markdown. Same trap as `docs/gotchas/an-empty-innerhtml-is-not-evidence.md`, seen from the other side.

## Why the per-scenario shims are not the answer, yet

Clipboard, `FileReader` and `execCommand` are installed five times across `support/pane/` and kept in step by hand. Hoisting them into `installBrowser()` behind options (`installBrowser({ clipboard, FileReader: true, execCommand: "copy" })`) would let every scenario state the browser it pretends to be in one line — and would make the *absence* of a shim mean something, which is what turns a fake into a specification. Until then, remember that a scenario which installs a shim is the only evidence that branch has.
