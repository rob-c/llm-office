---
name: live-office-testing
description: >-
  Run evidence-driven, non-destructive live and deterministic Microsoft Office tests
  for llm-office on macOS using WebKit, the hardened Accessibility driver, ground-truth
  oracles, collateral-damage diffs, deterministic stub replays, live-model suites, and
  isolated Tart macOS VMs. Use when verifying Office add-in changes, triaging plugin vs.
  model failures, mapping git diffs to release test suites, or orchestrating
  audit-fix-verify swarms.
---

# Live & Deterministic Office Testing (`llm-office`)

Runbook for executing repeatable, evidence-backed, non-destructive tests against `llm-office` on macOS without disturbing user documents, leaking secrets, or breaking repository invariants.

## 1. Architecture & 2-Layer Strategy

The testing harness under `tools/live/` is organized into four layers:

1. **Hardened Accessibility, WebKit & Transcript Parser**: `tools/live/ax.swift`, `tools/live/pane.sh`, `tools/live/wk.swift`, `tools/live/run-live.mjs`, `tools/live/transcript-parser.mjs`.
2. **Ground-Truth Oracles, Collateral Diff, Claims & Evidence**: `tools/live/office-inspect.mjs`, `tools/live/oracle-diff.mjs`, `tools/live/evidence.mjs`.
3. **Deterministic Stub Layer, Live Suites & Regression Map**: `tools/live/deterministic.mjs` (reuses `support/stub-server.mjs`), `tools/live/suites.mjs`, `tools/live/run-suite.mjs`.
4. **Tart macOS VM Isolation Kit**: `tools/live/vm/orchestrate.mjs`, `tools/live/vm/llmo-runner.swift`, `tools/live/vm/guest-run.mjs`.

### Always Follow the 2-Layer Order

Never jump straight to expensive, non-deterministic live LLM prompts when deterministic checks can isolate the fault first:

1. **Static & WebKit baseline (sequential — never run coverage and WebKit concurrently)**:
   ```bash
   npm run build && npm run verify
   npm run coverage
   node tools/live/run-live.mjs --only webkit
   ```
   Require `100.00%` line/branch/function coverage on `src/**` & `scripts/**`, `test/bundle.test.mjs` green, and WebKit `PASS=4 FAIL=0` (`csp=0 err=0`).
2. **Layer A — Deterministic Scripted-Model Layer FIRST (0 LLM tokens)**:
   - Uses `tools/live/deterministic.mjs` (`DETERMINISTIC_TRUTH_TABLES`, `buildStubScript`, `runDeterministicPlan`) backed by `support/stub-server.mjs` over local HTTPS (`https://localhost:8443`).
   - Replays fixed tool calls (`min`, `full`, `review`, `bad`, `edge` variants) through the real add-in adapter, changeset, and Office host.
   - Isolates `FAIL_PLUGIN` and `FAIL_OFFICE` deterministically with zero gateway tokens before running live models.
3. **Layer B — Live-Model Suites (Statistical Repeats)**:
   - Driven by `tools/live/run-suite.mjs` and the declarative catalogue in `tools/live/suites.mjs` (`smoke`, `excel-core`, `excel-scale`, `word-core`, `word-revisions`, `word-scale`, `ppt-core`, `ppt-audit-scale`, `pane`, `faults`, `regression`).
   - Always preview scope and turn budget first with `--dry-run`:
     ```bash
     node tools/live/run-suite.mjs --app excel --suite smoke --layer live --dry-run
     ```
   - Score live non-deterministic behavior statistically with **N=3 repeats** (`--repeat 3`, each in a fresh scratch document): `3/3` = `stable`, `1–2/3` = `flaky`, `0/3` = `failing` (via `aggregateRepeats`). Use `--repeat 1` only for `smoke` checks.

### Map `git diff --stat` to Minimal Release Suites

Before a release or after targeted edits, inspect `git diff --stat <prev>..<new>` and feed the changed paths into `mapDiffToSuites` from `tools/live/suites.mjs`:

```bash
git diff --stat <prev>..<new>
node -e '
  import("./tools/live/suites.mjs").then(({ mapDiffToSuites }) => {
    const files = process.argv.slice(1);
    console.log(JSON.stringify(mapDiffToSuites(files), null, 2));
  });
' $(git diff --name-only <prev>..<new>)
```

Run `smoke` + `regression` + the suites returned by `mapDiffToSuites` (e.g., `src/hosts/excel/**` -> `excel-*`, `src/hosts/word/**` -> `word-*`, `src/hosts/powerpoint/**` -> `ppt-*`, `src/core/**` / `src/ui/**` -> `pane`).

---

## 2. Hardened AX Driver & Transcript Parser

### `tools/live/ax.swift` & `tools/live/pane.sh`

Compiled binaries cache under `${TMPDIR:-/tmp}/llm-office-live/` (never inside the repo). Key primitives:

| Command | Purpose |
| --- | --- |
| `pane.sh trusted` | Verify macOS Accessibility trust before touching UI |
| `pane.sh is-vm` | Query `kern.hv_vmm_present` (`1` in guest VM, `0` on host) |
| `pane.sh windows <app>` | List open windows; verify zero scratch docs remain at end |
| `pane.sh dump-json <app> [doc]` | Dump pane web area as JSON nodes (depth cap 40) |
| `pane.sh window-id <app> [doc]` | Resolve `CGWindowID` for targeted `screencapture -x -o -l` |
| `pane.sh expand-all <app> [doc]` | Open all collapsed `AXDisclosureTriangle` nodes (re-reads frames after each click) |
| `pane.sh click-element <app> <match> [doc]` | Scroll/locate node and click its frame center via CGEvent |
| `pane.sh screenshot <app> <out.png> [doc]` | Capture Office window + pane (`window-id` + `screencapture`) |
| `pane.sh wait-turn <app> [doc] [timeout]` | Wait until `Stop` disappears, `Send` is enabled, and two reads 1s apart match; emits 15s heartbeats and flags `STUCK` after 180s unchanged while `Stop` is visible |
| `pane.sh trace <app> [doc]` | Expand `Thought` & `Office actions` disclosures and read pane |
| `pane.sh inspect <app> [doc]` | Capture independent AppleScript ground-truth JSON |
| `pane.sh logs <app> [lines]` | Tail Microsoft Office Diagnostics logs for add-in errors/HRESULTs |

Reliability and focus controls:

- **Automatic AX retries**: `ax.swift` retries transient `kAXErrorCannotComplete` or missing-window errors up to 3 times with exponential backoff (`0.5s`, `1.0s`, `2.0s`); exhaustion prints `HARNESS_ERROR:` to stderr and exits `75`.
- **Non-intrusive read-only mode**: Pass `--no-focus` (or `LLMO_NO_FOCUS=1`) on the host desktop to refuse `activate()`, window raising, and CGEvent clicks (`click-*`, `expand-all`, `key`, `poke`).
- **Explicit modes & multi-step confirmations**: Start each case with a fresh chat (`+`), set and verify the editing mode (`Read`, `Review`, `Append`, `Auto`) plus Word's `Track: ON`/`Track: OFF` pill, and explicitly model destructive confirmations (`Type DELETE to unlock destructive changes:` -> `Confirm & apply all`, plus re-confirm if the stale-document notice appears).

### Structured Transcript Parsing (`tools/live/transcript-parser.mjs`)

Parse `dump-json` output with `parsePaneAxTree(rootNode)` (or `parsePaneTextFallback(text)` when disclosures are unavailable):

- Extracts `user`, `thinking`, `thinkingLabel`, `actions` (`{ ok, verb, target, ms, error }`), `actionsSummary` (`{ label, reportedOk, reportedFailed, parsedOk, parsedFailed, mismatch }`), `answer`, `citations`, `notices`, `cards` (`{ risk, label, chip, why, included, enabled }`), `footer` (`{ applied, undo, undoAll, redo }`), `next`, `mode`, and `track`.
- Always check `actionsSummary.mismatch`: if the disclosure header counts disagree with parsed action rows, flag it as a parser/UI discrepancy.

---

## 3. Ground-Truth Oracles, Collateral Diff, Claims & Evidence

Never rely on the model's prose alone. Every write or verification case MUST compare independent before/after Office ground truth:

1. **Before & After Oracles (`tools/live/office-inspect.mjs`)**:
   - `inspectExcel`: ordered sheets, used-range address, values/formulas/numberFormats/bold/fills (bounded), tables, named ranges, conditional formats, data validation, freeze split row/col, charts (type/title/series/bounds/covered range), comments/notes, hidden sheets/rows/cols, activeSheet & selection.
   - `inspectWord`: paragraphs (0- & 1-based indices, text, style, listType/listString, alignment, `rawControlFlags` for literal `\n`/`\t`/`\r` or `\u0001`/`\u0002`), revisions, comments with `scopeText` & paragraph index, footnotes/endnotes, tables (`cellGrid`, `precedingParagraphIndex`), headers/footers, `trackRevisions`, `charCount`, selection, fields/contentControls.
   - `inspectPowerPoint`: `slideCount`, per-slide `layoutName`, `titleText`, `notesText`, shapes with per-paragraph `paragraphs` array (avoiding merged bullet text), geometry/z-order/`isPicture`/`isChart`, pairwise `overlaps` (`coveredFraction`), `emptyPlaceholders`, `untitledSlides`.
2. **Mandatory Collateral-Damage Diff (`tools/live/oracle-diff.mjs`)**:
   - Call `diffOracles(app, before, after, { expected, allowCollateral })`.
   - Missing expected mutations -> `EXPECTED_MISSING`.
   - Any mutation outside `expected` and `allowCollateral` -> `COLLATERAL` (fails by default; catches unintended edits to untouched paragraphs, cells, revisions, or slides).
3. **Claim Verification (`tools/live/oracle-diff.mjs`)**:
   - Call `checkClaims(transcript, afterOracle, diff, rules)` using built-in rules (`comment_scope`, `chart_no_overlap`, `freeze_top_row_only`, `applied_count_matches`, `no_notes_false_claim`, `citation_resolves`) or custom predicates -> `CLAIM_MISMATCH`.
4. **Verdicts, Secret Gate & Evidence Output (`tools/live/evidence.mjs`)**:
   - Classify via `classifyVerdict(...)` into `VERDICTS`:
     `PASS`, `FAIL_PLUGIN`, `GAP_PLUGIN`, `FAIL_MODEL`, `CLAIM_MISMATCH`, `FAIL_OFFICE`, `STUCK`, `TIMEOUT`, `HARNESS_ERROR`, `FLAKY`, `SECRET_LEAK`.
   - Persist evidence with `writeEvidenceBundle`, `appendLedger`, and `renderReport` (`report.md`, `regression.md`) **strictly outside the repo** at `~/llmo-live-results/<run-id>/` with directory mode `0700`.
   - `scanForSecrets` inspects every artifact before persistence (SHA-256 token match, raw secret match, credential heuristics). On match, the file is deleted immediately, verdict becomes `SECRET_LEAK`, and the run halts.

### Triage Order on Failure

1. Read artifacts in order: `diff.json` -> `actions.json` -> `thinking.txt` -> screenshots -> `diag.log.txt`.
2. Check the deterministic layer for the same verb:
   - Fails deterministically -> `FAIL_PLUGIN` or `FAIL_OFFICE`.
   - Passes deterministically -> inspect `thinking.txt` for `FAIL_MODEL` or `GAP_PLUGIN`.
3. Cross-check `REGRESSION_MAP` in `tools/live/suites.mjs` against prior `ledger.jsonl` (`new` / `still failing` / `fixed` / `regressed`).

---

## 4. Antigravity-Native Orchestration

### Command Execution (`run_command`)

- Pass `NotificationTimeoutSeconds` on long suites, WebKit checks, or VM cycles so the system notifies you cleanly instead of timing out on silence.
- **Never** poll with shell `sleep` loops; rely on `pane.sh wait-turn` (15s heartbeats) and `run_command` background notifications.

### Local Desktop vs. Isolated Tart VMs

- **Local desktop (sequential focus ONLY)**:
  - Run one Office app at a time in strict order: **Word -> Excel -> PowerPoint** (Outlook read-only only).
  - Never run two GUI/AX tests concurrently on the user's desktop.
- **Isolated Tart macOS VMs (up to 2 guests in parallel)**:
  - Orchestrate from the host using `tools/live/vm/orchestrate.mjs`:
    ```bash
    node tools/live/vm/orchestrate.mjs doctor
    node tools/live/vm/orchestrate.mjs cycle excel,word regression --layer stub
    node tools/live/vm/orchestrate.mjs cycle powerpoint regression --layer stub
    node tools/live/vm/orchestrate.mjs cycle excel,word smoke --layer live
    node tools/live/vm/orchestrate.mjs report ~/llmo-live-results/<run-id>
    ```
  - Subcommands: `doctor`, `up`, `job`, `pull`, `down`, `cycle <apps> <suites> --layer <stub|live>`, `report <run-dir>`, `watch` (opt-in VNC).
  - **Host isolation rule**: `orchestrate.mjs` MUST NEVER call `osascript`, `ax.swift`, `pane.sh`, or `screencapture` on the host. Jobs ship via `rsync` to `/Users/admin/llmo/spool/in/`; inside the guest, the signed `llmo-runner` LaunchAgent verifies `kern.hv_vmm_present == 1` and `.guest-marker`, executes `guest-run.mjs`, and writes `DONE`/`FAILED` markers.
  - Apple Virtualization allows **at most 2 running macOS guests** (1 Office app per guest). Always tear down guests with `down` and verify `tart list` leaves only golden images.

### `/swarm` Pattern for Audit-Fix-Verify Rounds

When running a full multi-agent audit-fix-verify cycle with `/swarm`:

- **1 `live-tester`** running sequentially on the GUI (or owning VM cycles) — never spawn two GUI testers on the same desktop.
- **Parallel fix workers** (`word-dev`, `excel-dev`, `ppt-dev`, `core-dev`) each in `workspace:"share"` with strictly disjoint file ownership.
- **1 read-only `verifier`** checking full `git show <sha>` diffs, `100.00%` coverage, Swift compilation, and `test/bundle.test.mjs` invariants, bouncing defects directly to the owning worker.
- **1 `integrator`** landing verified branches, running `npm run build && npm run verify`, `npm run coverage`, and `node tools/live/run-live.mjs --only webkit` sequentially.

### Mandatory Stop Conditions

Stop immediately, tear down scratch docs/guests, and report to the user if:

1. Three consecutive gateway errors (`HTTP 429` / `5xx`) occur.
2. Turn or request budget cap (`--max-turns` / `--max-requests`) is reached.
3. Golden VM self-test fails or `pane.sh trusted` returns false.
4. Any `SECRET_LEAK` is detected.

---

## 5. Non-Negotiable Safety & Repository Invariants

1. **Never touch user documents**:
   - Always create fresh scratch documents (`pane.sh new-doc`) or open per-case copies in `/tmp/llmo-case/`.
   - Close every scratch document without saving in a `finally` block (`pane.sh close-doc`).
   - Confirm `pane.sh windows <app>` shows zero leftover scratch documents before finishing.
   - Outlook is strictly **read-only** — never modify, draft-overwrite, or send messages.
2. **Never leak secrets**:
   - Never print, echo, log, pass on the command line, commit, or bake into VM golden images any API key or `~/.llm-office/config.json` secret.
   - Never capture screenshots while the Settings panel (`⚙`) is open.
   - Write all test outputs strictly outside the repository under `~/llmo-live-results/<run-id>/` (mode `0700`).
3. **Never bypass macOS security boundaries**:
   - Never attempt to bypass macOS screen locks (`CGSSessionScreenIsLocked`), Accessibility/Automation/Screen Recording TCC prompts, or system permission dialogs. If locked or untrusted, stop and ask the user.
4. **Enforce `test/bundle.test.mjs` invariants before any commit**:
   - Run `node --test test/bundle.test.mjs` (and `node --test test/live-*.test.mjs` when modifying harness code).
   - **Zero forbidden strings** (sibling project name/prefix, its city, or its university domain) anywhere in the repository.
   - **Zero AI contributor stamps** (`Co-Authored-By:` AI trailers or generator banners) in files or commit messages.
   - **Zero socket-listen calls** outside `scripts/serve.mjs`, `support/stub-server.mjs`, and `test/` — do not even include that literal token in Markdown documentation.
   - **Zero external npm dependencies** or bare module imports (`src/**` uses relative imports only; `scripts/`, `tools/`, `test/` use relative or `node:*` built-ins only).
   - **100.00% line, branch, and function coverage** across all `src/**` and `scripts/**` (`npm run coverage`), and `dist/` must match `npm run verify` byte-for-byte.
