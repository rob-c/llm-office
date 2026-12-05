# DEVREPORT: defects, risks and missing pieces found by review

Audit of `b37a49f` ("Fix deep-audit defects across core engine, UI, Excel, Word, and
PowerPoint"), which is `main`, `origin/main` and the build live at
`https://rob-c.github.io/llm-office/` (the live `index.html` is byte-identical to a fresh
`--pages` build of that commit). Written 2026-12-03. No code was changed to produce this.

Everything here is **new**: none of it is in `LIVE-TEST-FIXES.md`, and none of it is covered
by the fixes named in the tests added in `f45d6d0` and `b37a49f`.

## How to read this

- **Proven** means a script ran the shipped modules and showed the fault. The scripts were
  throwaway and lived outside the repository; each finding says what the script did, so it
  can be rebuilt in a few lines.
- **By reading** means the fault follows directly from the cited lines and was not run.
- **Not run against a real server** means the rule comes from a provider's published API
  contract, and no request was sent to that provider.
- Nothing in this report was run inside Excel, Word or PowerPoint. See "Not checked".

Line numbers are for `b37a49f`.

## Summary

| # | Area | Problem | Severity | Evidence |
| --- | --- | --- | --- | --- |
| 1 | Pane | Changes waiting for review vanish when the next message is sent | High | By reading |
| 2 | Pane | A turn that ends in an error forgets everything it did, including applied edits | High | By reading |
| 3 | Client | The 180 s request timeout cuts off any answer that streams for longer | High | Proven |
| 4 | Excel | `excel.search` scans only the first 2,000 cells and never matches formula text | High | Proven |
| 5 | Catalogue | Tool names contain a dot, which OpenAI's API does not accept | High | Not run against a real server |
| 6 | Changeset | Reviewed changes are re-ordered by risk, which moves position-based edits | Medium | Proven |
| 7 | Pane | The model is never told that queued changes were applied, discarded or undone | Medium | By reading |
| 8 | Pane | No context management: history, images and tool results grow without limit | Medium | By reading |
| 9 | Pane | Stop, the mode bar and Apply do not govern a turn that is already running | Medium | By reading |
| 10 | Agent/client | Retries are layered (up to 15 requests) and several failures are misclassified | Medium | Proven in part |
| 11 | Pane | Switching edits on starts in Auto, not Review | Medium | By reading; confirm intent |
| 12 | Undo | Any single entry can be undone out of order, but inverses are positional | Medium | By reading |
| 13 | Pane | With more than 20 queued changes, "Apply all" applies ones that are not shown | Medium | By reading |
| 14 | Pane | `system` messages are inserted mid-conversation | Medium | Not run against a real server |
| 15 | Pane | No fallback for models without tool calling or without vision | Medium | By reading |
| 16–25 | Various | Ten smaller defects | Low | Mixed |

Sections after the findings: dead code and test gaps, documentation drift, what was checked
and found clean, and what was not checked.

---

## High

### 1. Changes waiting for review vanish when the next message is sent

`src/ui/app.js:2472` replaces `state.changeset` with a new `Changeset` at the start of
every turn, unconditionally. Anything still "proposed" from the previous turn is gone: the
review card disappears on the next render, nothing is written to the transcript, and the
model is not told.

- The person loses work they had not yet decided on. Typing a follow-up such as "also make
  the header bold" while five changes wait is the natural thing to do.
- The model's last word on those changes is the tool result "queued for the user to review
  and apply; it has NOT been applied yet" (`src/core/changeset.js:380`). It carries on
  believing they are pending.

Direction: either carry pending changes into the next turn's changeset, or refuse to send
until they are applied or discarded, or discard them visibly and add a note to the
conversation. Whichever is chosen, the model needs to be told (see item 7).

### 2. A turn that ends in an error forgets everything it did

When the agent loop yields an `error` event, or `send()` catches a non-abort exception,
the pane sets `state.messages = prevMessages` (`src/ui/app.js:2623` and `:2649`). The whole
turn is removed from the conversation: the user's message, every tool call, every result.

Edits already applied in that turn stay in the document and in the undo journal. The
document state is re-synchronised in `finally` (`:2661`), so the next turn does not even
get the "document changed" note. The model starts the next turn with no record that it
wrote anything.

Three ordinary ways to reach this:

- The network drops at round 10 of a long turn.
- The context window is exceeded (see item 8).
- The round cap. The pane passes `maxRounds: 24` (`src/ui/app.js:2561`), and a turn that
  reaches it ends with "stopped after 24 rounds of tool calls" as an error. A deck of
  twelve slides built one call per round passes 24 easily. The header comment of
  `src/core/agent.js:5-9` says the pane passes no cap, which is no longer true.

Direction: on failure keep the turn's messages (sealed with `sealToolCalls`, as the
interrupted path already does at `:2603`) and append a note saying where it stopped.
Treat the round cap as a pause the person can continue from, not as an error.

### 3. The request timeout cuts off any answer that streams for longer than 180 s

`createLlmClient` builds `AbortSignal.timeout(timeoutMs)` and passes it to `fetch`
(`src/core/client.js:112`, `:186-194`). A signal given to `fetch` also aborts the response
body, so the timer covers the whole stream, not the wait for the first byte. The pane uses
the default, 180 s (`src/ui/app.js:263`).

Proven: a local server streamed one token every 100 ms for 1.2 s; the client was built
with `timeoutMs: 500`. The stream was aborted mid-answer ("The operation was aborted due
to timeout"), the agent classed it as transient, asked again from scratch twice, and then
failed. Three requests, no answer.

In the pane this means a slow local model that needs more than three minutes for one
reply is cut off, retried four more times (`retryAttempts = 4`), and fails after about
fifteen minutes having shown and erased the partial answer each time.

Direction: time out the wait for response headers, then switch to an idle timer that is
reset by every chunk.

### 4. `excel.search` scans only the first 2,000 cells and never matches formula text

`src/hosts/excel/index.js:655-679`. Two separate faults:

- **Truncated scan.** It reads the used range through `excel.read_range`, which caps a read
  at `LIMITS.readCells` (2,000, line 91) and returns the top-left block. `search` ignores
  the `truncated` flag and does not pass it on. Proven: with a 500×10 used range the
  adapter asked Excel for `getRangeByIndexes(0, 0, 200, 10)` only. Rows 201 to 500 are
  never searched, and the result says nothing about it.
- **Formulas never match.** Line 666 reads `data.formulas?.[r]?.[c]` as a matrix, but
  `read_range` returns `formulas` as a list of `{cell, formula}` objects (line 577).
  Proven: with `=VLOOKUP(A2,Rates!A:B,2,FALSE)` in B2, `search("VLOOKUP")` returned no
  hits, while a search for a cell value on the same sheet worked. The catalogue says the
  verb finds "cells whose value or formula contains a string".

A model that searches a real workbook and gets "no hits" will report that the thing is
not there.

Direction: load `values` and `formulas` for the search itself, in blocks, over the whole
used range; say so in the result when the scan was limited.

The same matrix assumption is at `src/ui/app.js:481` (item 17).

### 5. Tool names contain a dot

`toolDefinitions()` sends the catalogue names as they are: `excel.read_range`,
`meta.ask_person` (`src/core/verbs.js:171`). All 180 names fail the pattern
`^[a-zA-Z0-9_-]{1,64}$`.

OpenAI documents function names as "a-z, A-Z, 0-9, or contain underscores and dashes,
with a maximum length of 64", and rejects others with a 400. Azure OpenAI and other
servers that validate against the same schema behave the same way. Lenient servers
(Ollama, llama.cpp, vLLM, many gateways) accept dots, which is why this has not shown up.

Not run against a real server: no request was sent to OpenAI. If the rule applies as
published, every turn with document tools on fails against `api.openai.com`, and the pane
is described as working with any OpenAI-compatible API.

Direction: map names on the wire (for example `excel__read_range`) and map them back when
a call arrives; keep the dotted names everywhere else.

---

## Medium

### 6. Reviewed changes are re-ordered by risk, which moves position-based edits

`Changeset.ordered()` (`src/core/changeset.js:146-185`) sorts approved changes by risk
phase: additive, structural, overwrite, destructive. `applyPending` uses that order
(`src/ui/app.js:2214`; undo and redo pass `preserveOrder: true`, the reviewed path does
not). Only changes with an identical anchor string keep their relative order.

A model writes its calls in the order it means them, and positions in later calls assume
the earlier ones have happened. Proven with the shipped `Changeset`:

| Proposed by the model | Applied as |
| --- | --- |
| write `A10`, then insert a row at 5 | insert row 5, then write `A10` (one row above the intended cell) |
| Word: delete a paragraph, then insert after paragraph 2 | insert first, then delete |

The same turn in Auto mode applies in the model's order, so Review and Auto can produce
different documents from the same calls.

Direction: keep the model's order whenever a structural or destructive change is in the
set, or re-base positions when re-ordering. The `AFTER_WRITES` rule (charts and pivots
after their data) is the only re-ordering that is clearly safe.

### 7. The model is never told what happened to queued changes

Apply, Discard, Undo, Redo and Restore write a line to the transcript and nothing to the
conversation (`src/ui/app.js:2239`, `:2254`, `:2280`, `:2311`, `:2349`). `state.messages`
is not touched, and the document state is re-synchronised straight after, so no "document
changed" note is produced either.

On the next turn the model still holds "queued … NOT applied yet" for changes that have
in fact been applied, or applied in part, or thrown away. It may propose them again or
build on changes that do not exist.

Direction: append one short note to `state.messages` for each of these actions, naming
the changes by their preview and outcome.

### 8. No context management in the pane

`runAgent` trims history only when given `contextTokens` (`src/core/agent.js:102`,
`:356-362`). The pane does not pass it (`src/ui/app.js:2546-2562`), and there is no
setting for it. So:

- Every tool result (up to 60,000 characters each) and every image stays in
  `state.messages` and is sent again on every later request.
- When the server finally rejects the request for length, the error is classed as
  unrecoverable, the turn is rolled back (item 2), and every following turn fails the
  same way until the person presses New chat.
- The tool catalogue alone is about 56 KB (roughly 14,000 tokens) in Excel, 28 KB in
  Word and 26 KB in PowerPoint, on every request. A local server with a small default
  window (Ollama's default is a few thousand tokens) truncates this silently.

`README.md:613` lists context trimming as a feature of the agent loop.

Direction: a context-size setting (or a sensible default) passed to `runAgent`, and a
visible message when history is shortened.

### 9. Stop, the mode bar and Apply do not govern a running turn

- **Mode is fixed at the start of the turn.** `send()` reads the mode once
  (`src/ui/app.js:2435`) and builds the runner with it (`:2485`). The mode buttons stay
  enabled while a turn streams (`:962-976`). Clicking **Read** to halt an Auto turn
  changes the pill and nothing else: the turn keeps writing. The same applies when the
  Auto timer expires mid-turn (`:242-255`).
- **Apply works during a turn.** The per-item and Apply-all buttons are disabled only by
  `state.applying` (`:1119`, `:1175`), so queued changes can be applied while the agent is
  still adding to the same changeset and reading the document.
- **Stop cannot interrupt a call in flight.** The loop checks the signal between actions
  (`src/core/agent.js:246`). An Office call that never returns leaves the pane streaming
  for good, with Send disabled. `ppt.add_image` waits on a `setSelectedDataAsync` callback
  with no timeout (`src/hosts/powerpoint/index.js:944-949`); in the sweep described below
  it was the one verb that hung against a stand-in that never calls back.

Direction: have the runner read the mode on each call and only ever tighten it; disable
Apply while streaming, or lock it; race long Office calls against the abort signal.

### 10. Layered retries and misclassified failures

- **Fifteen requests.** `client.chat` makes up to three attempts
  (`src/core/client.js:113`, `:185`), and the agent loop repeats that call up to five
  times (`src/core/agent.js:104`, `:180`). A server answering 503 or 429 gets up to 15
  requests for one round. With the 180 s timeout, a server that hangs holds the turn for
  up to 45 minutes before an error is shown.
- **`Retry-After` is lost.** The client honours it between its own attempts, but the
  error it finally throws does not carry it (`src/core/client.js:206`), so the agent
  falls back to its own backoff (`src/core/agent.js:381`).
- **Unreachable is never retried by the agent.** The `UNRECOVERABLE` pattern contains
  `refus` (`src/core/agent.js:29`). Proven: `isTransient` returns `false` for the
  client's own `UNREACHABLE` sentence ("The server refused the key, refused the
  cross-origin request, or could not be reached") and for `connect ECONNREFUSED …`, even
  though `ECONN` is in the transient list.
- **Numbers in prose count as status codes.** The same pattern matches a bare `400`,
  `404` and so on anywhere in the message. Proven: "upstream busy, waited 400 ms" is
  classed as unrecoverable.

Direction: retry in one layer only; carry `status` and `retryAfterMs` on `LlmError`;
classify by status and error code first, and by text only when there is neither.

### 11. Switching edits on starts in Auto, not Review

`effectiveMode()` returns `"yolo"` whenever writes are allowed and the person has not
picked a mode (`src/ui/app.js:213-218`), and `syncDefaultMode()` arms it at start-up and
on every Save (`:233-240`). Ticking "…and let it edit this document" therefore puts the
pane straight into the least restrictive mode: additive, overwriting and structural
changes apply without review. Destructive changes still ask.

`src/core/policy.js:15` says `DEFAULT_MODE = "review"`, and the file's header lists "a
user or environment can only ever tighten the effective mode" as an invariant. The README
describes the four modes but does not say which one is the starting point.

This may be deliberate (the settings comment calls the switch "write … without asking
again"). If it is, the README and the checkbox label should say so. If it is not, the
default should be Review.

### 12. Single-entry undo with positional inverses

The timeline offers **Undo** on every applied entry (`src/ui/app.js:1241`), and
`planUndo({ kind: "one" })` returns that one entry with no check on what was applied
after it (`src/core/undo.js:55-80`). Many inverses are positions or "the selection":

- `word.replace_paragraph` restores text at the original paragraph index
  (`src/hosts/word/index.js:1524`). After a later insert or delete above it, that index
  is a different paragraph.
- `word.replace_selection` and `word.apply_style` (selection target) act on whatever is
  selected when Undo is pressed (`:1536`, `:1575`).
- `word.search_replace` is undone by replacing the first occurrence of the new text with
  the old (`:1542`). If the new text already existed earlier in the document, Undo
  changes that earlier, original text instead.
- Excel row and column inserts and PowerPoint slide indexes have the same shape.

Direction: allow single-entry undo only for the newest live entry, or only when no later
entry is structural; otherwise offer "undo this and everything after it" (`kind: "after"`
already exists).

### 13. "Apply all" applies changes that are not shown

Up to 50 changes may wait (`MAX_PENDING_CHANGES`, `src/core/changeset.js:265`). Above the
grouping limit the review card lists the first 20 and prints "…and N more queued changes"
(`src/ui/app.js:1142-1143`). The Apply button still applies every pending change
(`:1176`): the hidden ones have no checkbox, no diff and no "why".

Direction: page or scroll the list, or make the button apply only what is displayed.

### 14. `system` messages in the middle of the conversation

The external-change note and the interruption note are `role: "system"`
(`src/core/document-state.js:145`, `:160`). They are placed after earlier turns
(`src/ui/app.js:2513`, `:2604`) and kept in history (`:2629-2631`).

Several chat templates accept a system message only as the first message (strict
templates for Mistral- and Gemma-family models on vLLM and llama.cpp are the usual
examples) and reject the request otherwise. Not run against such a server.

Direction: send these notes as `user` messages with a clear prefix, or fold them into the
system prompt that is rebuilt each turn.

### 15. No fallback for models without tool calling or vision

- **Tools.** The request always carries `tools` when document tools are on
  (`src/ui/app.js:2554`). A model or server that does not support tool calling answers
  400 and the turn fails; the only remedy is to switch document tools off in Settings.
  `runAgent` has a prose-action path (`extractActions`, `repair`,
  `src/core/agent.js:93-96`, `:210-231`) but nothing in the repository provides an
  extractor, so it cannot be reached.
- **Vision.** `visionAllowed` is never passed, so it is always true
  (`src/core/agent.js:97`). A capture verb or an attached image sent to a text-only model
  fails the request. There is no setting, and `modelLabel` is never set either.
- **Read-only mode still offers every write tool** (`:2465`). The model is refused when
  it calls one. That is safe, but it costs the full catalogue on every request and
  wasted rounds.

---

## Low

| # | Where | Problem | Evidence |
| --- | --- | --- | --- |
| 16 | `src/core/citations.js:130-160` | A numbered list with blank lines between items renders as separate lists, so every item is numbered 1. Nested bullets are flattened. | Proven: `"1. first\n\n2. second\n\n3. third"` gives three `<ol>` elements |
| 17 | `src/ui/app.js:481` | The grid diff's "before" never shows a formula, for the same reason as item 4: `read.formulas` is a list, not a matrix. An overwritten formula is shown as its value. | By reading |
| 18 | `src/ui/app.js:1854-1871` | Attachments: any file that is not an image is read as text, so a dropped `.xlsx`, `.pdf` or `.docx` is sent as garbage; text is cut at 24,000 characters with no notice to the person or the model; images have no size limit and are re-sent every turn; a failed read is an unhandled rejection. | By reading |
| 19 | `src/ui/app.js:731`, `:776`, `:889` | Save, Save profile and the profile chips in the Settings view work while a turn is streaming and replace the client and guard under it. The header popover has the guard (`:562`), these do not. | By reading |
| 20 | `src/core/settings.js:265-268` | A base URL with a query string (classic Azure OpenAI needs `?api-version=…`) produces `…?api-version=…/chat/completions`. `validate()` says nothing. | By reading |
| 21 | `src/core/sse.js:11-15` | `statusOf` uses `error.code ?? error.status`. A string code such as `rate_limit_exceeded` hides a numeric `status` beside it, so the failure has no status. | By reading |
| 22 | `src/ui/app.js:2765-2767` | If the host adapter fails to start, the only trace is `console.error`. The pane carries on as a plain chat with no message that document tools are missing. | By reading |
| 23 | `src/core/client.js:151`, `:186-187` | `AbortSignal.any` needs Safari 17.4 or later (Office on macOS uses the system WebKit). On an older WebKit every chat request throws a `TypeError` before it is sent. | By reading |
| 24 | `src/core/document-state.js:87-104` | External-change detection compares sheet names, paragraph and slide counts and slide titles. Editing cell values or the text of a paragraph by hand is not detected, so Auto mode is not dropped and no note is sent. | By reading |
| 25 | `src/hosts/registry.js` (`gateVerbs`) | `HOSTS[def.host]` is looked up with `ppt`, but the key is `powerpoint`, so the "not available in this version of …" reason says "ppt". | By reading |

---

## Dead code and test gaps

- **`src/core/tools.js` (452 lines) and `src/ui/office-host.js` (475 lines) are not in the
  bundle.** Nothing in `src/` imports them; `dist/index.html` contains none of their tool
  names. They are the first, eleven-tool version of the document tools.
  `test/tools.test.mjs` (12 tests) tests only them, so 12 of the 130 tests cover code the
  product does not run.
- **`describeTurnError`** (`src/core/errors.js:67-93`) is exported and unused; the pane
  uses `hintFor` in `app.js`.
- **`trimForContext`, `extractActions` and `repair`** are implemented in or wired into the
  agent loop but unreachable from the pane (items 8 and 15).
- **`src/ui/app.js` (2,775 lines) has no unit tests.** `test/origin-audit.test.mjs` loads
  the built page in headless Chrome for one turn against a stub; nothing tests send,
  apply, discard, undo, redo, restore, the mode bar or the review card. Items 1, 2, 7, 9
  and 13 all live there.
- **`test/office-engine.test.mjs`** covers the specific fixes of the last two commits.
  There is no test that runs every catalogue verb through its adapter.

## Documentation drift

| Where | Says | Actually |
| --- | --- | --- |
| `src/core/agent.js:5-9` | The pane passes no round cap | The pane passes 24 (`src/ui/app.js:2561`) |
| `README.md:599` | 75 Excel, 41 Word, 27 PowerPoint and 7 meta verbs | 88, 50, 35 and 7 (the table at `README.md:292` is right) |
| `README.md:389` | The catalogue adds about 100–135 KB per request | Measured 56 KB (Excel), 28 KB (Word), 26 KB (PowerPoint) |
| `README.md:613` | The agent loop does context trimming | Not reachable from the pane (item 8) |
| `README.md:315` | Tools: "whether the model may read the current selection" | Wording from the eleven-tool version |
| About 45 comments in `src/` | Cite `docs/01` to `docs/20` (`docs/12` eleven times); `src/core/policy.js:2` calls `docs/12-changeset-modes-and-policy.md` "the specification" | None of those files is in this repository; they belong to the sibling project |
| `src/core/errors.js:63` | Names `ElmError` as the source of error codes | That class is the sibling project's; the naming test does not catch it because the pattern needs a word boundary |
| `LIVE-TEST-FIXES.md` | Items 6 to 11 open | `f45d6d0` and `b37a49f` change the code for all of them; none has been re-run in the real apps |

## Checked and found clean

- **HTML injection through model output.** `renderMarkdown` escapes `&`, `<` and `>`
  before anything else, builds every tag itself, escapes attribute values in citation
  chips, and renders links as inert text. Streaming text goes in as `textContent`. No
  path from model output or document content to markup was found.
- **Undefined names.** TypeScript 5.9 in `checkJs` mode over `src/`, `scripts/` and
  `support/` reports no unresolved identifier. Its other reports were read and are
  JSDoc-typing noise.
- **Adapter crashes.** A throwaway harness ran all 173 host verbs through
  `adapter.execute` and `captureInverse`, with required-only and all-parameters
  arguments, against a permissive stand-in for Office, for a populated and an empty
  document. No verb threw a JavaScript error; every failure was a `HostError` with a
  sensible message. The one exception is the `ppt.add_image` hang in item 9. This shows
  the code paths do not crash; it says nothing about what real Office does.
- **Declared parameters.** Every parameter in the catalogue is read by its
  implementation or passed through to another verb.
- **Skills.** All 14 skills name only verbs that exist, on hosts they are declared for.
- **Build and deployment.** `node scripts/build.mjs --check` passes; the live page equals
  a `--pages` build of `b37a49f`.
- **Tests.** All ten test files pass on `b37a49f` when run one at a time: 130 tests, 0
  failures.

## Not checked

- **Nothing was run in Excel, Word or PowerPoint.** That needs Excel's pane to be pointed
  away from the real gateway again, and it was not asked for. So the pane rewrite of
  `4ebb706` and the adapter fixes of `f45d6d0` and `b37a49f` are still unverified in the
  real apps, and items 1, 2, 7, 9 and 13 have not been watched happening in a pane.
- **Items 5 and 14** rest on providers' published rules; no request was sent to them.
- **`scripts/`** (sideload, serve, build, audit, icons, manifest) was covered only by its
  own tests, not read line by line.
- **`src/ui/app.css`, `taskpane.html` and accessibility** were not reviewed.
- **Word and PowerPoint adapters** were read in part (the Word inverse logic, the
  PowerPoint image path) and otherwise covered only by the sweep.

## Suggested order of work

1. Items 1, 2 and 7 together: they are one theme (the conversation and the document
   falling out of step) in one file.
2. Item 3, then item 10: both are in the request path and small.
3. Item 4: small and self-contained.
4. Item 5 and item 14: confirm against a real strict server first, then fix.
5. Items 6, 9, 12 and 13: review-and-undo safety.
6. Item 11: a decision for the owner, then a one-line change either way.
7. A live re-test in the three apps before anything else is built on top.
