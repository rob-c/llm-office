# Live & Deterministic macOS Office Testing Tools

Native macOS test harness for verifying `llm-office` end-to-end across WebKit, real Microsoft Office desktop apps (Excel, Word, PowerPoint, and read-only Outlook), deterministic scripted-model replays, and isolated Tart macOS guest VMs.

For Antigravity (`agy`) agent sessions, the workspace skill [`.agents/skills/live-office-testing/SKILL.md`](../../.agents/skills/live-office-testing/SKILL.md) is discovered automatically and encodes the full runbook, triage flow, and `/swarm` orchestration pattern.

## 4-Layer Architecture

### Layer 1 — Hardened Accessibility, WebKit & Transcript Parser
- **`wk.swift` + `run-live.mjs`**: Drives real macOS `WKWebView` (the exact engine Office for Mac embeds) to verify CSP, zero runtime errors, Network Guard containment, `index.html` → `taskpane.html` Office redirect, and live server CORS.
- **`ax.swift` + `pane.sh` + `pane.applescript` + `click.jxa`**: Hardened macOS Accessibility driver with:
  - `dump-json` (depth-40 JSON AX tree of the pane web area) and `window-id` (`CGWindowID` for targeted `screencapture -x -o -l`).
  - `expand-all` (opens every collapsed `AXDisclosureTriangle`, re-reading frames after each click) and `click-element`.
  - `wait-turn` (polls until `Stop` disappears, `Send` is enabled, and two reads 1s apart match; emits 15s heartbeats and flags `STUCK` after 180s unchanged while `Stop` is visible).
  - Exponential retry backoff (`0.5s`, `1.0s`, `2.0s` on transient `kAXErrorCannotComplete` or missing window -> `HARNESS_ERROR`, exit code `75`).
  - `is-vm` (`kern.hv_vmm_present`) and `--no-focus` / `LLMO_NO_FOCUS=1` guard refusing focus-stealing or CGEvent calls during read-only host checks.
- **`transcript-parser.mjs`**: Converts `dump-json` AX trees (or text fallback) into structured turns (`user`, `thinking`, `actions`, `actionsSummary` with reported-vs-parsed mismatch checks, `answer`, `citations`, `notices`, `cards`, `footer`, `next`, `mode`, `track`).

### Layer 2 — Ground-Truth Oracles, Collateral Diff, Claims & Evidence
- **`office-inspect.mjs`**: Independent AppleScript/JXA document oracles for Excel (sheets, values/formulas/formats, tables, named ranges, conditional formats, data validation, freeze state, charts + covered cell range, comments, hidden state, selection), Word (0- & 1-based paragraphs, styles/lists, raw control-character flags, revisions, comment scopes, footnotes/endnotes, tables, headers/footers, track-changes state), and PowerPoint (per-slide layout/title/notes, per-paragraph shape text, pairwise overlap matrix, empty placeholders, untitled slides).
- **`oracle-diff.mjs`**:
  - `diffOracles`: Compares before/after oracle snapshots against declarative `expected` assertions (`EXPECTED_MISSING`) and flags any unexpected mutation outside `allowCollateral` as `COLLATERAL` damage.
  - `checkClaims`: Verifies model prose against ground truth (`comment_scope`, `chart_no_overlap`, `freeze_top_row_only`, `applied_count_matches`, `no_notes_false_claim`, `citation_resolves`, custom predicates) -> `CLAIM_MISMATCH`.
- **`evidence.mjs`**:
  - Verdict classifier (`PASS`, `FAIL_PLUGIN`, `GAP_PLUGIN`, `FAIL_MODEL`, `CLAIM_MISMATCH`, `FAIL_OFFICE`, `STUCK`, `TIMEOUT`, `HARNESS_ERROR`, `FLAKY`, `SECRET_LEAK`) and N-repeat aggregator (`stable` / `flaky` / `failing`).
  - Secret-leak scanner (`scanForSecrets`) run before writing any artifact; deletes offending files and halts with `SECRET_LEAK` on match.
  - Writes structured evidence bundles, `ledger.jsonl`, `report.md`, and `regression.md` strictly outside the repository under `~/llmo-live-results/<run-id>/` (mode `0700`).

### Layer 3 — Deterministic Stub Layer, Live Suites & Regression Map
- **`suites.mjs`**: Declarative catalogue covering Excel (`X-01`..`X-26`), Word (`W-01`..`W-21`), PowerPoint (`P-01`..`P-16`), cross-cutting Pane (`C-01`..`C-16`), and Fault Injection (`F-01`..`F-09`); named suite groupings (`smoke`, `excel-core`, `excel-scale`, `word-core`, `word-revisions`, `word-scale`, `ppt-core`, `ppt-audit-scale`, `pane`, `faults`, `regression`); `REGRESSION_MAP`; `selectCases`; and `mapDiffToSuites(changedFiles)`.
- **`deterministic.mjs`**: Replays scripted OpenAI-compatible tool-call plans (`DETERMINISTIC_TRUTH_TABLES`, `buildStubScript`, `runDeterministicPlan`) by reusing `support/stub-server.mjs` (0 LLM tokens) to isolate `FAIL_PLUGIN` / `FAIL_OFFICE` before spending live model quota.
- **`run-suite.mjs`**: CLI runner supporting `--app`, `--suite`, `--cases`, `--layer stub|live`, `--repeat <N>`, `--max-turns <N>`, `--out <dir>`, and `--dry-run`, with turn pacing, budget caps, and three-strike consecutive gateway-error abort.
- Legacy end-to-end scripts (`realistic-scenarios.mjs`, `deep-office-tests.mjs`, `adversarial-probe.mjs`) remain available for ad-hoc checks.

### Layer 4 — Tart macOS VM Isolation Kit (`tools/live/vm/`)
- **`vm/orchestrate.mjs`**: Host-side CLI (`doctor`, `up`, `job`, `pull`, `down`, `cycle`, `report`, `watch`) running up to **2 parallel copy-on-write Tart macOS guests** (one Office app per guest) over SSH/`rsync` with **zero local UI automation** (never invokes `osascript`, `ax.swift`, `pane.sh`, or `screencapture` on the host).
- **`vm/llmo-runner.swift`**: Signed in-guest LaunchAgent binary that refuses to run unless `kern.hv_vmm_present == 1` and `/Users/admin/llmo/.guest-marker` exists; dequeues jobs from `spool/in`, writes 10s heartbeats to `progress.log`, enforces timeouts, and writes `DONE` or `FAILED`.
- **`vm/guest-run.mjs`**: In-guest job executor guarded by the same VM check, running deterministic or live suites inside the isolated session.

## Prerequisites

- macOS with Xcode Command Line Tools (`swiftc`, `codesign`).
- Node.js `>= 22.5` (required for `node:sqlite` in `scripts/config.mjs`).
- Accessibility permission granted to your terminal (or to `llmo-runner` inside a guest VM) in **System Settings → Privacy & Security → Accessibility**.
- Configured `~/.llm-office/config.json` (`npm run config -- show`) and sideloaded manifests (`npm run sideload -- status`).
- Optional for Layer 4 VM isolation: Tart (`brew install cirruslabs/cli/tart`) and a provisioned `golden-office` base image.

Compiled Swift helpers (`ax`, `wk`) are cached under `${TMPDIR:-/tmp}/llm-office-live/` so zero binaries are created inside this repository.

## Quick Start

```bash
# 1. Dry-run a suite plan & budget check without touching Office
node tools/live/run-suite.mjs --suite smoke --dry-run
node tools/live/run-suite.mjs --app excel --suite excel-core --layer stub --dry-run

# 2. Check host / VM prerequisites and Accessibility trust
node tools/live/vm/orchestrate.mjs doctor
tools/live/pane.sh trusted
tools/live/pane.sh is-vm

# 3. Run real macOS WebKit (wk.swift) & config audits
node tools/live/run-live.mjs --only config
node tools/live/run-live.mjs --only webkit

# 4. Run deterministic (0-token stub) or live-model suites
node tools/live/run-suite.mjs --app excel --suite regression --layer stub
node tools/live/run-suite.mjs --app word --suite smoke --layer live --repeat 1
node tools/live/run-suite.mjs --app powerpoint --suite ppt-core --layer live --repeat 3

# 5. Run isolated Tart VM cycles (host desktop stays untouched; max 2 guests)
node tools/live/vm/orchestrate.mjs cycle excel,word regression --layer stub
node tools/live/vm/orchestrate.mjs cycle powerpoint regression --layer stub
node tools/live/vm/orchestrate.mjs cycle excel,word smoke --layer live
node tools/live/vm/orchestrate.mjs report ~/llmo-live-results/<run-id>

# 6. Run harness unit tests & repository hygiene invariants
node --test test/live-transcript-parser.test.mjs test/live-oracle-and-verdict.test.mjs test/live-suites-and-vm.test.mjs test/bundle.test.mjs
```

### Driving a Single Office Task Pane Directly

```bash
tools/live/pane.sh windows powerpoint
tools/live/pane.sh open powerpoint
tools/live/pane.sh dump-json powerpoint        # structured AX JSON tree
tools/live/pane.sh expand-all powerpoint       # open all collapsed disclosures
tools/live/pane.sh wait-turn powerpoint        # 15s heartbeats, 180s stuck detection
tools/live/pane.sh trace powerpoint            # expand Thought & Office actions, then read
tools/live/pane.sh inspect excel               # independent AppleScript ground-truth JSON
tools/live/pane.sh screenshot word /tmp/w.png  # targeted CGWindowID capture
tools/live/pane.sh logs word 40                # scan Office Diagnostics log for add-in errors
tools/live/pane.sh mode powerpoint Review
tools/live/pane.sh ask powerpoint "Give me a one-sentence snapshot of this deck."
LLMO_NO_FOCUS=1 tools/live/pane.sh read word   # read-only without stealing focus
```

## Testing an Unreleased Local Build Live in Office

To test local edits before publishing to GitHub Pages:

```bash
npm run build -- --pages https://127.0.0.1:8443/
npm run serve -- --port 8443 --tls   # serves dist/ locally over HTTPS
# Sideload the local manifest, reload the task pane, then run run-suite.mjs or realistic-scenarios.mjs
```

## Evidence Layout & Verdicts

All run artifacts are written outside the repo to `~/llmo-live-results/<run-id>/` (mode `0700`):

- `run.json` & `ledger.jsonl`: build metadata, Office versions, model ID, per-attempt verdicts, and timings.
- `<app>/<case>/<repeat>/`: `prompt.txt`, `pane.ax.json`, `transcript.json`, `oracle.before.json`, `oracle.after.json`, `diff.json`, `claims.json`, screenshots, `diag.log.txt`, `verdict.json`.
- `report.md` & `regression.md`: pass rates, grouped findings, and regression status (`fixed` / `still failing` / `not run`).

Verdicts: `PASS`, `FAIL_PLUGIN`, `GAP_PLUGIN`, `FAIL_MODEL`, `CLAIM_MISMATCH`, `FAIL_OFFICE`, `STUCK`, `TIMEOUT`, `HARNESS_ERROR`, `FLAKY`, `SECRET_LEAK`.

## Safety & Repository Rules

- **User documents are off-limits**: Live suites operate exclusively on blank scratch documents (`new-doc`) or disposable copies under `/tmp/llmo-case/` and close them without saving (`close-doc`) in cleanup. Outlook is tested **read-only** only — no messages are modified or sent.
- **Secrets never leak**: API keys and `~/.llm-office/config.json` credentials are never printed, logged, passed as CLI arguments, committed, or baked into VM golden images. Screenshots are refused while Settings is open, and `scanForSecrets` halts runs immediately with `SECRET_LEAK` on any match.
- **Results stay outside the repo**: Keep outputs in `~/llmo-live-results/` so gateway hostnames or transient data never enter the git tree scanned by `test/bundle.test.mjs`.
- **Never bypass macOS security boundaries**: Do not attempt to bypass screen locks (`CGSSessionScreenIsLocked`) or Accessibility/Automation/Screen Recording permission prompts.
- **Repository invariants**: Keep zero forbidden project/vendor strings, zero AI contributor stamps, zero external npm dependencies, and zero socket-listen calls outside `scripts/serve.mjs`, `support/stub-server.mjs`, and `test/`.
