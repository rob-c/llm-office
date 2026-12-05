# TESTFINDINGS — what the test suite found, and how to fix it

This is a work list, not a changelog. Every finding below is a behavioural claim with a
reproduction you can run in ten seconds, a place in the source, and a sketch of the fix. It was
written by reading the suite's results, not by reading the code and guessing.

The suite is 109 files and 5,590 tests, all passing, at **100.00% lines / 100.00% branches / 100.00% functions** across all 62 files in `src/**` and `scripts/**` (`npm run coverage`). **Everything in this document is covered by a green test today.**

See also: `docs/instructions/adding-a-test.md` (conventions, the coverage-map guard, how the fakes
work) and `docs/gotchas/` (things that have already bitten somebody). This file is not part of the
bundle: `scripts/build.mjs` never reads the repository root, so it cannot reach `dist/`.

## How to run things

```bash
npm test                     # the whole suite (~16 s, no dependencies)
npm run coverage             # 100% lines / branches / functions across src/** and scripts/**
node --test test/excel-adapter.test.mjs   # one file
npm run verify               # does dist/ match a fresh build of this tree?
npm run build                # rebuild dist/ after changing src or scripts
```

Reproductions below use `support/fake-hosts.mjs`, the shared Office fakes. They are plain
JavaScript, so this works with no test harness:

```bash
node --input-type=module -e '
import "./src/core/catalogue.js";
import { createExcelAdapter } from "./src/hosts/excel/index.js";
import { fakeExcel } from "./support/fake-hosts.mjs";
const excel = createExcelAdapter({ Excel: fakeExcel().Excel });
console.log(await excel.execute({ verb: "excel.format_range", args: { address: "A1", bold: "false" } }));
'
```

## How the pieces relate

```mermaid
flowchart LR
  A["model tool call<br/>JSON arguments"] --> B["createActionRunner<br/>src/core/changeset.js"]
  B -->|"read"| C["adapter.execute(verb, args)"]
  B -->|"write"| D["policy: decide(mode, risk)"] --> E["review card<br/>preview + why"]
  B -->|"ask"| F["changeset queue"]
  C --> G["hosts/excel · word · powerpoint · outlook"]
  G --> H["result the model reads back"]
  E --> I["applyChangeset"] --> G
  J["ui/office-host.js<br/>the older, smaller bridge"] -.->|"same verbs, different code"| G
```

## Triage

All findings (**F1–F21**, **D1–D4**, and harness gaps **H1–H6**) are fixed and pinned with regression tests.

### Fixed since this list was written

Each of these now refuses, parses, or renders properly; the reproduction that used to show the bug now shows the repair.

| Was | Now |
| --- | --- |
| F1 `bold: "false"` / `wrap_text: "no"` turned formatting **on** | shared `asBoolean()` parses `"false"`/`"no"`/`"0"` as `false`, refuses non-booleans with `INVALID_ARGUMENT` across Excel, Word, PowerPoint, and Outlook |
| F2 a write with no `values` wrote an empty cell | `INVALID_ARGUMENT values must be a non-empty 2D array of rows, e.g. [["Region", "Sales"], ["North", 100]]` |
| F3 `sort_range` without `keys` failed as a JS error | `INVALID_ARGUMENT sort_range needs keys: [{ column: 2, ascending: true }] — column numbers count from 1 inside the range` |
| F4 a missing sheet came back as `ItemNotFound` | `INVALID_ARGUMENT there is no sheet “Nope”; this workbook has: Sheet1` |
| F5 `font_size: "12"` was silently dropped | coerced to 12 pt, and reported as `changed: ["font size"]`; invalid values refused |
| F6 `set_named_range` accepted `""` | `INVALID_ARGUMENT name must be a non-empty Excel defined name (e.g. TaxRate or Q1_Sales)` |
| F7 `add_sheet` skipped Excel's naming rules | `INVALID_ARGUMENT sheet name “a/b:c*” contains a character Excel refuses` |
| F8 `insert_table` accepted 0 × 0 | `INVALID_ARGUMENT rows must be an integer between 1 and 100` |
| F9 the build mangled `export { a } from …` | rewritten as `const __llmRe0 = await __llmRequire("…"); __llmExport({ a: __llmRe0.a })` |
| F10 `conditional_format.value` had no `type` | `{ "type": "number", … }`; `UNTYPED` set in `test/verb-schemas.test.mjs` is empty |
| F11 `resolveSource({ state: null })` threw | returns `null` instead |
| F12 `"empty"` vs `"absent"` vocabulary | standardized on `"absent"` in `scripts/config.mjs` and tightened in `test/config*.test.mjs` |
| F13 two shipped skill keywords routed nowhere | removed inert `"chart"` and `"wording"`; `INERT` map in `test/skill-keywords.test.mjs` is empty |
| F14 `set_internal_link` wrote `'undefined'!A1` | `INVALID_ARGUMENT target_sheet is the sheet the link goes to, e.g. "Sheet2"` |
| F15 `compactRecord` stopped at 4 messages / 2 transcript entries even when over `maxBytes` | trims down to 1 message / 1 transcript entry and clips oversized bodies so tight budgets are respected |
| F16 refused `planUndo` / `planRedo` put unevaluated changes in `entries` | refused plans return `entries: []` (nothing will run) and `considered: target` |
| F17 `scripts/build.mjs` `## When to use` regex used `/m` with `$`, stopping at the first newline so skill triggers were never extracted | fixed lookahead to `(?=\r?\n##\s\|(?![\s\S]))` and updated `skills/excel-publish-prep/SKILL.md` so `"print ready"` routes cleanly |
| F18 `excel.search` in `src/hosts/excel/index.js` indexed `data.formulas` as a 2D matrix instead of `[{ cell, formula }]` objects | maps `data.formulas` by cell address before matching formula text |
| F19 `prefetchDiffsForPending` in `src/ui/app.js` also indexed `read.formulas` as a 2D matrix, so review diffs never showed before-formulas or fired `gridWarning` | maps `read.formulas` by cell address using `parseRange` + `formatCell` |
| F20 `restoreToPoint` in `src/core/restore-flow.js` returned `revertedIds: []` because `entry.inverse` lacked `id`, so rewinding never marked journal entries `reverted: true` | attaches `id: entry.changeId` to inverse copies and returns `revertedIds` (and `[]` when already at the checkpoint) |
| F21 `refreshDocumentHints` in `src/ui/app.js` read `snap?.slides` from `ppt.snapshot`, which returns `{ count, outline }`, so PowerPoint untitled-slide insight chips never appeared | reads `snap?.outline` |
| D1–D4 `config show` null-origin crash, `listModels` `"null"` suffix, unhandled `FileReader.onerror`, uncoded `captureInverse` errors | all four fixed and pinned with tests |
| H1–H6 test harness gaps in `support/fake-dom.mjs` & pane doubles (attribute selectors, `window.addEventListener`, `document.settings`, `classList.toggle(name, force)`, clipboard/FileReader shims, `prepend` text wrapping) | all six fixed in `support/fake-dom.mjs` and the 27 scenarios under `support/pane/` |

That is the workflow this document is for: fix, re-run the reproduction, delete the entry.

## Consistency: the two doors

`src/ui/office-host.js` (the bridge) and `src/hosts/excel/index.js` (the adapter) expose overlapping
verbs. They already disagree about input validation, and every disagreement is a bug in one of them:

| Argument | Bridge (`ui/office-host.js`) | Adapter (`hosts/excel/index.js`) |
| --- | --- | --- |
| `values` missing/empty | refuses: "values must be a non-empty 2D array of rows" | writes one empty cell (F2) |
| `bold`/`wrap_text` | applied only when `typeof === "boolean"`, otherwise ignored | truthiness, so `"false"` is true (F1) |
| unknown sheet | host error passed through | host error passed through (F4) |

Pick the adapter as the standard (it is what the runner and the MCP relay call), make the bridge
delegate where it can, and delete the duplicate validation that cannot be shared. `test/tool-runner.test.mjs`
and `test/excel-document-bridge.test.mjs` pin the bridge's current refusals — keep those messages.

---

## Coverage status

`npm run coverage` enforces **100.00% lines, 100.00% branches, and 100.00% functions** across every file in `src/**` and `scripts/**` (62 files total), and passes cleanly:

- **`src/ui/app.js`**: driven end-to-end through the DOM, storage, and stubbed network by 27 scenarios under `support/pane/` (boot, settings, chat, review, destructive gate, history & encrypted file metadata, profiles, skills, config import/export, streaming, retries, citations, drift, undo/redo/rewind, Excel, Word, PowerPoint, Outlook, and attachments) — 100.00% lines / branches / functions, with dead unreachable catches removed.
- **`src/hosts/**`** (Excel `index.js`, `extra.js`, `inverse.js`, `verbs.js`; Word; PowerPoint; Outlook; registry): 100.00% lines / branches / functions, including pivot/slicer CRUD in `src/hosts/excel/extra.js`.
- **`src/core/**`** (all 37 modules): 100.00% lines / branches / functions, including IndexedDB + Web Crypto encrypted history storage and compaction.
- **`scripts/**`** (all 10 CLI/build/server/sideload scripts, including `scripts/serve.mjs` TLS wiring and `scripts/preview.mjs`): 100.00% lines / branches / functions.

## Adding the regression test that pins your fix

- Put the case in the file that already owns the module: `test/excel-adapter.test.mjs`,
  `test/word-adapter.test.mjs`, `test/ppt-adapter.test.mjs`, or `test/build-and-audit.test.mjs`.
- Drive the adapter through `execute({ verb, args })` with `support/fake-hosts.mjs` — never call an
  `impl` directly, because the door is where the fence, the version counter and the error mapping live.
- Assert the **message**, not just the code: `assert.match(err.message, /there is no sheet “Nope”; this workbook has: Sheet1/)`.
  A finding is fixed when the model can repair from the sentence.
- When a fix changes a test that pinned the old behaviour, change the test in the same commit and say
  so in the message. The suite is the specification; it is not allowed to lag.

## Deliberate behaviour — do not "fix" these

- **A verb that needs a newer Office says so** (`UNSUPPORTED` with the version): `ppt.capture_slide`,
  `word.list_tracked_changes`, `excel.capture_range`. That is the ceiling of the API, not a bug.
- **Outlook has no send verb, ever.** Writes open pre-filled drafts. `test/rule-tables.test.mjs` and
  `test/outlook-adapter.test.mjs` enforce it; do not add a "send" for convenience.
- **The write-path fence refuses fetches, not links.** `=HYPERLINK(...)`, an `<a href>` in a draft and a
  `cid:` inline image are allowed on purpose (`src/core/external.js`). Adding them to the rules would
  refuse ordinary writing.
- **A whole column or row address is refused** (`A:A`, `1:1`) in the adapter, because 1,048,576 cells
  is not a write anybody meant. `guardAddress` is the fence; keep it.
- **A read after a write carries `calculation: "…may be out of date"`** until `excel.calculate`. That
  warning is the feature.
- **`dist/` is generated.** Never edit it; run `npm run build` and let `npm run verify` prove it.

---

## Suite hygiene

- **An empty `innerHTML` is not evidence.** The fake's `innerHTML` only reflects markup assigned through `html:`; appended children read as `""`. Read `textContent`, `classList`, or `querySelector*`.
- **`adapterFor` takes its fixture second.** `adapterFor({api, host}, {scalars})` — written as a `fixture:` key of the first argument it is silently ignored and the default double is built.

---

Verified at 5,590 passing tests across 109 test files (`npm run coverage`: 100.00% lines / 100.00% branches / 100.00% functions; `npm run verify`: green). If a new finding is discovered, add a reproduction here and delete it once pinned by a passing regression test.
