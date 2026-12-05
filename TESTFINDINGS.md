# TESTFINDINGS — what the test suite found, and how to fix it

This is a work list, not a changelog. Every finding below is a behavioural claim with a
reproduction you can run in ten seconds, a place in the source, and a sketch of the fix. It was
written by reading the suite's results, not by reading the code and guessing.

The suite is 85 files and ~5,090 tests, all passing. **Everything in this document is covered by a
green test today** — either the behaviour is asserted as-is (so a fix is a visible diff) or it is a
gap nothing asserts. Both cases are marked per finding.

See also: `docs/instructions/adding-a-test.md` (conventions, the coverage-map guard, how the fakes
work) and `docs/gotchas/` (things that have already bitten somebody). This file is not part of the
bundle: `scripts/build.mjs` never reads the repository root, so it cannot reach `dist/`.

## How to run things

```bash
npm test                     # the whole suite (~16 s, no dependencies)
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

All sixteen findings (**F1–F16**) are fixed and pinned with regression tests.

### Fixed since this list was written

Each of these now refuses or parses properly; the reproduction that used to show the bug now shows the repair.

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

## Coverage gaps — places a bug would still be green

- **`src/ui/app.js`** (the ~3,700-line DOM controller) is no longer unreached: the allow-list entry in
  `test/coverage-map.test.mjs` is gone and 21 scenarios under `support/pane/` drive it — boot, settings,
  chat, review, destructive gate, history, profiles, skills, config import/export, streaming, Outlook,
  attachments. It stands at 90.45% lines / 72.37% branches. What is left is ordinary untested logic
  (the next-query strip's edit button, the six `hintFor` codes, the empty-selection branches per host)
  plus five branches no shipped interaction can produce — `send`'s outer catch, `diffPreviewEl`'s final
  `return null`, the three "nothing failed, so catch it anyway" arms — which should be deleted rather
  than annotated.
- **The pivot and slicer verbs in `src/hosts/excel/extra.js`** now have behavioural tests for the
  halves that used to refuse: `sort_pivot` and `filter_pivot` run against a fixture whose pivot fields
  are named (`Row 1`, `Row 2`, `Value 1`), and `create_slicer` is tested for the refusal that lists the
  tables the workbook does have. What still needs the fake is `update_pivot`'s rows/columns/filters
  arguments and a slicer that actually exists to delete.
- **`scripts/serve.mjs` TLS path** — `startServer({ tls })` is only exercised over plain HTTP. Generating
  a certificate in a test is slow; `ensureCertificate` and `trustInstructions` are tested, the wiring is not.
- **`scripts/preview.mjs`** runs at import time (no exports), so it cannot be tested without refactoring
  it into `buildPage()` + `main()` the way `build.mjs` and `serve.mjs` already are. Worth doing for the
  same reason those were.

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

## Found while driving the pane's coverage (branch `main-covered`)

Everything here was found by running the suite, not by reading the code and guessing. Each entry
names the tree it is true of: **live in `main`** means the defect still reproduces here; **fixed on
`main-covered`** means the branch carries the repair and the test that pins it.

### Live in `main`, fixed on `main-covered`

| # | What happens | Where | Reproduction | Fix |
| --- | --- | --- | --- | --- |
| D1 | `config show` dies on a fresh machine: `error: Cannot read properties of null (reading 'url')`, exit 1 | `scripts/config.mjs:78` — `defaultPagesUrl({env}).url`, and that function answers `null` when the checkout has no `homepage`, the environment names no address and the git remote is not a Pages one | `node -e 'import("./scripts/config.mjs").then(({main})=>main(["show","--home","/tmp/empty"],{out:{write(){}},err:{write:(s)=>console.log(s)},env:{}}))'` | treat a null discovery as "I do not know the address" and say what to do; let `show`/`path` answer without one. 15 of the suite's own tests were red on this |
| D2 | a model-list failure with no remedy prints the literal word **null**: `The server answered 500 when asked for its models.null` | `src/ui/app.js` `listModels` catch — `messages.replaceChildren(h(...), hintFor(error) ? h(...) : null)` | settings screen → List models against a server that answers 500 | build the children array and filter the null: `replaceChildren(...[err, hint].filter(Boolean))` |
| D3 | a pasted file that will not read **kills the pane**: `FileReader.onerror` rejects `handleAttachmentFiles`, nothing catches it, and the unhandled rejection leaves the pane silent | `src/ui/app.js` `handleAttachmentFiles` | paste an image whose reader fires `onerror` (evicted blob, corrupt file) | wrap each file's read in `try/catch` and push a transcript warning; the other files in the same paste still arrive |
| D4 | the undo path throws an **uncoded** `Error` at the pane: `excel.copy_range` with an argument that will not parse gives `Table1 is not a cell address like B2` with no `code` | `src/hosts/excel/index.js` `captureInverse` — the one adapter entry point not wrapped in `asHostError` | `captureInverse({verb:"excel.copy_range", args:{source:"Table1", …}})` | wrap the `inverse(change)` call in `asHostError`, as `execute` has been |

### Missing components — the test harness, not the product

These are not bugs in `src/`. They are the fakes answering less than a browser does, and each one
made reachable pane code unreachable (and two tests pass vacuously).

| # | Missing | Consequence | Where |
| --- | --- | --- | --- |
| H1 | attribute selectors — `matchesSimple` knew `#id`, `.class`, `tag` and whitespace descendants only | `querySelectorAll("button.cite[data-anchor]")` returned `[]`, so `app.js:401-406` (wire a click on each citation) never ran and a test that clicked "a citation" asserted nothing | `support/fake-dom.mjs` |
| H2 | the fake `window` is Node's global, which has no `addEventListener` | the pane's `focus` listener (`app.js:509-511`) was never attached; a scenario that patched the global *after* `startPane` captured nothing | `support/fake-dom.mjs` `installBrowser` |
| H3 | no `Office.context.document.settings` in any pane double | `docMetaStore.isSupported()` was false everywhere, so the hidden in-file metadata card, its switch and the boot restore (~90 lines) could not run | every `openPage({Office: {context: {document: {}}}})` |
| H4 | `classList.toggle(name, force)` ignores `force` and flips on every call | the live-selection pill's `off` class depends on how many times it was redrawn, not on the state; an assertion on it is a trap | `support/fake-dom.mjs:110` |
| H5 | `document.execCommand`, `FileReader`, `navigator.clipboard` are absent | three copy fallbacks and both attachment readers are cold until a scenario installs them — and the shims have already drifted (two `navigator` redefinitions, two `FileReader` classes) | `support/pane/config-io.mjs`, `composer-keys.mjs`, `outlook.mjs` |
| H6 | `prepend("a string")` throws `TypeError: Cannot create property 'parentNode' on string` where a browser inserts a text node | latent; nothing calls it today, and the next caller will get a fake-shaped crash | `support/fake-dom.mjs:139-146` |

### Suite hygiene

- **A green file and a red suite.** `node --test test/config-tool.test.mjs` passed 50/50 while the full run had 15 failures, all of them D1. Run the failing file alone before believing an ordering effect; a `TypeError` from deep inside the code is a crash on every fresh machine, not a test-order problem.
- **An empty `innerHTML` is not evidence.** The fake's `innerHTML` only reflects markup assigned through `html:`; appended children read as `""`. Three attempts at the pane's ghost-text layer were given up on because of it. Read `textContent`, `classList` or `querySelector*`.
- **`adapterFor` takes its fixture second.** `adapterFor({api, host}, {scalars})` — written as a `fixture:` key of the first argument it is silently ignored, the default double is built, and five tests passed against the wrong double.

---

Written against the tree at 2,582 passing tests, revised against `main-covered` (2,736 tests, all green). If a finding no longer reproduces, delete it here
rather than leaving a stale claim — the reproduction is the finding.
