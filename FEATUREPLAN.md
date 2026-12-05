# FEATUREPLAN — five features, all inside the one-origin contract

Five features: **(1) one-click "explain this selection"**, **(2) follow the document's own
conventions**, **(3) a visible plan before the first tool call**, **(4) onboarding inside the
pane**, **(5) sensitivity labels**. The request named onboarding twice; it is one feature here.

The constraint, in the words the product already publishes (`dist/network-contract.txt`): *"This
page, from the host you opened it from, and Microsoft's Office.js … then the base URL you typed
into Settings, and only that … no telemetry, analytics, error reporting, update check, font,
image, CDN, GitHub API or address of ours."*

Every feature below is designed so that **not one new origin, script, font, image or socket is
added**. The proof is mechanical: `test/bundle.test.mjs` asserts *"the page contains no address but
the ones in the inventory"* against `src/core/contract.js:26-30`, which holds exactly three
entries (Office.js, its origin, and an inert bundler placeholder). A feature that added a URL would
fail that test before it reached review.

---

## 0. Cross-cutting rules every phase obeys

| Rule | Why | Where it bites |
| --- | --- | --- |
| No new absolute URL in `src/` | `test/bundle.test.mjs` enumerates addresses and fails on an unknown one | any "help link", "docs link", "report a bug" idea — the landing page exists for that |
| No new external script, style, font or image | the CSP is a `meta` element with a `sha256` hash of the inline script; a second script needs a second hash | onboarding screenshots must be inline SVG or CSS, not hosted PNGs |
| Logic in `src/core/*.js`, DOM in `src/ui/app.js` | `app.js` is the only file still short of 100% coverage, and `TESTFINDINGS.md` already says to move pure decisions out of it | every feature below names a core module with its own test file |
| Every refusal is a `HostError` with a `CODES` value | `docs/rules/verb-refusals-carry-a-code.md` | `meta.plan` validating its arguments; the label reader |
| Every new `src/` module must be reached by a test | `test/coverage-map.test.mjs` walks the import graph and asserts no unlisted file | each new module gets `test/<module>.test.mjs` |
| Every new pane behaviour is a scenario, not an assertion in `app.js` | `support/pane/*` run as processes and are measured for coverage | five new scenarios, registered in `test/app-pane.test.mjs` `CASES` |
| New settings keys go in `KNOWN_IMPORT_KEYS` | `src/core/settings.js:387` — otherwise an exported config silently drops them | `onboardedAt`, `labelPolicy` |

---

## 1. Feature: one-click "explain this selection"

### 1.1 Behaviour

In every host, when the document has a live selection, the composer shows a single button —
**Explain** — beside the selection pill. One press sends a turn whose prompt is generated locally
from the selection and whose answer must cite the exact anchors it read. No typing, no menu, no
model round-trip to decide what to ask.

It is available in Read mode (it writes nothing), and the button is hidden when there is no
selection or when `state.streaming`.

### 1.2 What already exists (so this is smaller than it looks)

- `state.liveSelection` with `{ host, sheet, address, label, contextText, active }`, refreshed by
  `refreshLiveSelection()` and shown by the pill (`src/ui/app.js`, `useSelection`, `#use-selection`).
- `excel.get_selection`, `word.read_selection`, `ppt.get_selection`, `outlook.read_message`.
- `insightsFor(host, facts, {limit})` in `src/core/context-hints.js` — already turns facts into
  `{tone, text, prompt}` chips.
- `linkifyCitations` + `renderMarkdown` (`src/core/citations.js`) and the `button.cite[data-anchor]`
  wiring — a cited answer is already clickable.

### 1.3 New module — `src/core/explain-selection.js`

```js
export function explainRequest({ host, selection })  // → { prompt, anchors: string[], title }
export function explainChips({ host, selection, facts }) // → [{ id, label, prompt }]
```

- `explainRequest` is a pure function: host + selection → the sentence to send, with the anchors
  spelled in the host's own citation form (`Sales!B2:B9`, `¶14`, `slide 3`) so rule 5 of the system
  prompt ("Cite what you read") has something to cite.
- Per host: Excel asks what the range computes and where its inputs come from; Word asks what the
  passage says and how it relates to the rest; PowerPoint asks what the slide is doing and what the
  deck says elsewhere; Outlook asks what the message is asking for and what it commits to.
- `explainChips` offers the two or three narrower questions the selection supports ("trace the
  formula", "which cells does it read", "what changes if this is 10% lower") — the same shapes
  `insightsFor` already emits, so the strip and the button agree.

**No selection → no chip.** An empty selection is the `!addr` / empty-text branch that
`refreshLiveSelection` already reaches; the plan treats it as "highlight something first", not as
an error.

### 1.4 UI (`src/ui/app.js`, additive)

- A `tool-btn` `#explain-selection`, drawn next to `#use-selection`, disabled when
  `!state.liveSelection?.active || state.streaming`.
- `onclick` → `loadIntoComposer(explainRequest(...).prompt)` **and** `send()` — one click means one
  turn, not two. (Composer is filled first so a person who aborts still sees what was asked.)
- Alt-click (or a long-press on touch) → fill the composer only, for people who edit the question
  first. The title attribute says so.

### 1.5 Tests

| Test | Asserts |
| --- | --- |
| `test/explain-selection.test.mjs` | the prompt for each host names the anchors; an empty selection produces no request; `explainChips` never offers more than three |
| `support/pane/explain.mjs` (Excel frame) | select a range via the double's `getSelectedRange`, the button appears and is enabled; one click sends a turn; the answer's citation is a `button.cite[data-anchor]` that calls `adapter.navigate` |
| `support/pane/explain-word.mjs` | the same for Word (paragraph anchor `¶n`), and the button is disabled with no selection |

### 1.6 Acceptance

- One press from a selection produces an answer with at least one working citation, in all four
  hosts.
- `npm run coverage` does not lose a point; `explain-selection.js` at 100% lines.
- No new URL in the bundle.

---

## 2. Feature: follow the document's own conventions

### 2.1 Behaviour

Before the first write of a turn, the pane reads the open document's own conventions — the number
formats in use, the styles applied, the theme, the table style — into a small **style profile**, and
that profile is given to the model as a clause of the system prompt. A model that has been told
"this workbook formats money as `#,##0.00 [$£-809]`, dates as `dd/mm/yyyy`, and headings are
`Heading 1` in 14pt bold" writes edits that look as though the same person made them.

It is **read-only and advisory**: it changes no document, adds no origin, and works in Read mode.
There is one Settings switch — *Follow this document's formatting* — on by default when document
tools are on.

### 2.2 New module — `src/core/style-profile.js`

```js
export function profileFromFacts({ host, formats, styles, theme, tableStyles })
  // → { numberFormats: [{sample, count}], styles: [{name, count}], theme: {name, palette}, notes: [] }
export function styleProfileClause(profile, { limit = 6 })
  // → "" | "CONVENTIONS IN THIS DOCUMENT (follow them unless the user asks otherwise): …"
export function dominates(profile) // → boolean: is there a clear majority format worth preferring?
```

Rules the module encodes, each testable:

- Only conventions that appear **more than once** are stated; one oddly formatted cell is not a
  convention (`count > 1`).
- A format shared by ≥60% of numeric cells is stated as *the* format; otherwise the top two are
  listed with their counts, so the model knows it is a mix.
- Word: the style of the selection's paragraph wins over the document's most common style when they
  differ — that is what "keep writing like this" means.
- PowerPoint: the theme's fonts and the deck's dominant type size come from `ppt.read_theme`;
  `normalize_typography` already exists for the repair side.

### 2.3 Where the facts come from (all existing verbs)

| Host | Verbs | Cost |
| --- | --- | --- |
| Excel | `excel.read_format` over the used range (or the selection), `excel.list_tables` for table styles | one `load`+`sync`, cached per document version |
| Word | `word.list_styles` plus `word.read_selection`'s `style` | one call, cached |
| PowerPoint | `ppt.read_theme`, `ppt.read_slide_geometry` | one call, cached |

Refresh policy: recompute when `state.adapter.version()` has changed since the last profile, at
most once per turn, and never while `state.streaming`. Keep it in `state.styleProfile`.

### 2.4 Wiring (three lines, in existing seams)

1. `src/ui/app.js` `send()`: after `snapshot`, `state.styleProfile = await profile...` (guarded by
   the settings switch), then
2. `buildSystemPrompt({ …, extra: [extraContext, styleProfileClause(state.styleProfile)].filter(Boolean).join("\n\n") })`
   — `extra` is already the documented seam (`src/core/prompt.js:63`, `app.js:2979`).
3. Nothing else. The model decides how to apply it; the write path does not silently reformat,
   because silent reformatting is a behaviour change a person did not ask for.

### 2.5 Tests

| Test | Asserts |
| --- | --- |
| `test/style-profile.test.mjs` | a single occurrence is not a convention; 60% is "the" format; a mix lists two; Word's selection style beats the document default; an empty/blocked read returns `{}` and an empty clause |
| `support/pane/conventions.mjs` (Excel) | a formatted sheet produces a prompt containing the format string (the stub server records the system message); the switch off produces a prompt without it |
| `support/pane/conventions-word.mjs` | the Word clause names the paragraph's style |

### 2.6 Acceptance

- With the switch on, a turn on a formatted workbook sends a system prompt containing at least one
  concrete format string from that workbook; with it off, none.
- The profile read happens at most once per turn (assert on the double's call log).
- `style-profile.js` at 100%.

---

## 3. Feature: a visible plan before the first tool call

### 3.1 Behaviour

When a turn is likely to change the document (any write verb is offered, i.e. not Read mode), the
pane asks the model for a **plan** first and shows it as a card above the changes:

```text
Plan
 1. Read Sales!A1:F40 to find the columns            (read)
 2. Write the total in F2:F40 as a formula            (overwrite, 39 cells)
 3. Format F2:F40 as currency                         (overwrite)
Assumptions: the header row is 1; months are in column A.
[ Run it ]   [ Edit the request ]   [ Cancel ]
```

In **Auto** mode the plan is shown and the turn continues without waiting (a two-second grace to
press Cancel). In **Review** and **Append** the turn *stops* at the plan and waits for Run — the
plan is the cheapest possible moment to disagree with the model, before any token is spent writing.
Read-only turns get no plan.

### 3.2 New verb — `meta.plan`

Added to `src/core/verbs.js` (it is a `meta` verb, so it is offered on every host —
`verbs.js:180`):

```js
def("meta", "plan", {
  risk: RISK.READ,
  description: "State what you are about to do, before doing it. Call this first when the request will change the document.",
  parameters: {
    steps: { type: "array", items: { type: "object" }, description: "One entry per intended action: { what: string, verb?: string, where?: string, estimate?: string }" },
    assumptions: { type: "array", items: { type: "string" } },
    risks: { type: "array", items: { type: "string" } },
  },
  required: ["steps"],
  preview: (a) => `Plan: ${(a.steps ?? []).length} step(s)`,
});
```

- **No new module for the verb itself**: `meta.plan` is executed by the pane's tool runner, like
  `meta.skills_load`, and returns `{ ok: true, result: { accepted: true } }` only after the person
  presses Run (or immediately in Auto).
- Validation lives in `src/core/plan.js` so it is testable without a host:

```js
export function normalisePlan(args)        // → { steps, assumptions, risks, problem }  (problem = a sentence)
export function planGate({ plan, mode })   // → { wait: boolean, graceMs: number, note: string }
export function planSummary({ plan, mode })// → the one line the activity drawer shows afterwards
```

- `normalisePlan` refuses with `INVALID_ARGUMENT` (via `HostError`) when `steps` is empty or a step
  has no `what`; `planGate` waits in `review`/`append`, and in `yolo` returns
  `{ wait: false, graceMs: 2000 }`.

### 3.3 Wiring

- `src/core/prompt.js`: one new rule, injected only when writes are allowed —
  *"Before your first change, call `meta.plan` with what you intend to do. Keep each step to one
  clause. Then continue."*
- `src/ui/app.js`: a `planGate` around the tool runner — when a `meta.plan` call arrives, render
  the card, and if `wait`, park the turn on a promise that the Run button resolves (the ask-card
  pattern already exists for `meta.ask_person`, including its cancelled path).
- The card reuses the review card's markup conventions (`#review-card`, `.review-item`) so the
  styles and the coverage tests come for free.

### 3.4 Tests

| Test | Asserts |
| --- | --- |
| `test/plan.test.mjs` | an empty step list is refused with a code and a sentence; a step without `what` is refused; `planGate` waits in review/append and not in auto; the summary line names the count |
| `test/verb-sweep.test.mjs` | already sweeps every verb — `meta.plan` must run or refuse with a code, never a `TypeError` |
| `test/office-engine.test.mjs:60` | the verb count goes 221 → 222 and the comment to "214 Office verbs + 8 meta tools" |
| `support/pane/plan.mjs` | in Review, a write request draws the plan card and **no** write reaches the adapter; Run sends the writes; Cancel abandons the turn with the transcript saying so; in Auto the writes arrive after the grace |
| `support/pane/plan-read.mjs` | a read-only turn draws no plan |

### 3.5 Acceptance

- No write reaches the adapter before Run in Review/Append, proved by the double's call log.
- The plan card renders the model's steps verbatim, never a paraphrase.
- `plan.js` at 100%; the coverage map still green with the new module reached.

---

## 4. Feature: onboarding inside the pane

### 4.1 Behaviour

First run — no settings stored, or `onboardedAt` absent — the pane shows a four-step walkthrough
instead of dropping the person into a Settings form that assumes they know what a base URL is.

```text
1  What this is            one paragraph, and the one sentence about what leaves the machine
2  Point it at a model     base URL + key, with three one-line examples
                           (Ollama on this laptop · LM Studio · a hosted API)
3  Choose what it may do   read the document / edit it / which mode — with the DELETE gate explained
4  Try it                  three example prompts for this host, and a "where things are" map
                           (mode bar, Skills, Review card, Network panel)
```

Every step is skippable; the last one has *Done* which sets `onboardedAt` (an ISO date) and drops
into the chat. It is reachable later from Settings → *Show the walkthrough again*.

### 4.2 New module — `src/core/onboarding.js`

```js
export function onboardingSteps({ host, settings })   // → [{ id, title, body, fields: [], examples: [], done: () => boolean }]
export function nextStep({ host, settings, done })    // → the step id to resume at
export function onboardingComplete(settings)          // → boolean
export function providerExamples()                    // → [{ label, baseUrl, note }] for the three common shapes
```

- Pure, host-aware copy: Excel's examples talk about ranges, Word's about paragraphs. No markup, no
  DOM, so it is tested as data.
- `providerExamples()` returns literal strings — `http://127.0.0.1:11434/v1` (Ollama),
  `http://127.0.0.1:1234/v1` (LM Studio), `https://api.example/v1` — **not links**, so nothing in
  the page gains a URL a person could be sent to. (The bundle test would count an `<a href>`.)
- `done()` per step is a predicate over settings, so a returning person is resumed, not restarted.

### 4.3 UI

- A new view `state.view === "welcome"`, entered at boot when `!onboardingComplete(state.settings)`,
  and left by *Done*.
- The step bodies are plain paragraphs; the only visual assets are the existing `LOGO_MARK_SVG` and
  CSS — no hosted images, so the CSP needs no new hash and the contract gains no address.
- Keyboard: `Enter` advances, `Escape` skips to the end (accessibility, and it is what people do).

### 4.4 Tests

| Test | Asserts |
| --- | --- |
| `test/onboarding.test.mjs` | four steps for each host; `nextStep` resumes at the first unfinished one; `onboardingComplete` false until `onboardedAt`; `providerExamples` returns plain strings, all loopback or example domains |
| `support/pane/onboarding.mjs` | empty storage boots into the walkthrough, not Settings; typing a base URL in step 2 survives to step 3; Done sets `onboardedAt` in storage and lands on chat; reloading with `onboardedAt` set starts on chat |
| `support/pane/onboarding-resume.mjs` | a half-configured profile resumes on step 3 |

### 4.5 Acceptance

- A first run never shows the raw Settings form first.
- The walkthrough renders with no network request after load (assert on the guard's contact list).
- `onboarding.js` at 100%.

---

## 5. Feature: sensitivity labels

### 5.1 Behaviour — what it is, and what it deliberately is not

The pane **reads** the document's sensitivity label where the host exposes one, shows it in the
title bar next to the host name, and uses it as a **local policy input**: a document labelled above
a threshold you set cannot be written to outside Review mode, and the review card says why.

It does **not** ask any service what a label means, does not fetch a label policy, does not check
an entitlement, and does not report the label anywhere. That is the whole point: MIP in the cloud
means Graph plus an identity token — two origins — and this design gets most of the value of the
feature for none of that.

### 5.2 New module — `src/core/labels.js`

```js
export function normaliseLabel(raw)                    // → { id, name, sensitivity?, tooltip? } | null
export function labelRank(label, order = DEFAULT_ORDER)// → number  (0 = none/public … 4 = highly confidential)
export function labelPolicy({ label, mode, allowWrites, threshold, unknownIsRestricted })
  // → { restricted: boolean, allowedModes: string[], note: string, banner: null | { tone, text } }
export function labelFromOffice(office)                // →
  //   { status: "available"|"unavailable"|"pending", label, reason }
```

Design points that are decisions rather than details:

- **`DEFAULT_ORDER`** is a name list, not a scheme: `["public","general","internal","confidential","highly confidential"]`, matched case-insensitively with `startsWith`, so a localised or
  custom label that shares a word still ranks. An unknown name ranks as *confidential* — the safe
  side — and says so in the tooltip.
- **`unknownIsRestricted`** (default **on**): when the host does not expose labels at all, the pane
  behaves as if the document were above the threshold *only* if the person has turned the switch
  on. Default behaviour on an API-missing host is `status: "unavailable"`, no restriction, and a
  quiet "labels unavailable in this host" line — because silently disabling writes on a host that
  cannot report labels is worse than saying so.
- **`labelFromOffice(office)`** is the only host-facing function and it is defensive by
  construction: `office?.context?.sensitivityLabels` may be absent (older builds), `getAsync` is
  callback style, and it must never block the pane. It returns `pending` and the caller races a
  **800 ms** timeout — the same pattern `officeReady()` already uses.

### 5.3 Wiring

- `src/ui/app.js`: a `refreshLabel()` called from `boot()` and from `refreshDocumentHints()`, in a
  `try/catch`, storing `state.label` and `state.labelStatus`.
- The title bar gains `#label-chip` (hidden when `status !== "available"`).
- `applyPending()` asks `labelPolicy(...)` first: if `restricted` and `mode` is not in
  `allowedModes`, the review card's Apply is disabled with the note as its title, and a transcript
  warning explains how to proceed (switch to Review and type DELETE, or ask the owner of the
  document).
- **Settings**: one card, *Documents marked confidential*: threshold selector (default
  *Confidential*), and `unknownIsRestricted` (default off). Both keys join
  `KNOWN_IMPORT_KEYS` in `src/core/settings.js:387`.

### 5.4 Tests

| Test | Asserts |
| --- | --- |
| `test/labels.test.mjs` | ranking for the five names plus an unknown; `labelPolicy` restricts above the threshold and permits below; unavailable host with `unknownIsRestricted` off permits and with it on restricts; the note is a full sentence in both directions |
| `support/pane/labels.mjs` | an Excel frame whose double exposes `sensitivityLabels.getAsync` shows `#label-chip` with the name; a write in Auto mode on a "Highly Confidential" document is refused and the card explains; switching to Review with DELETE allows it |
| `support/pane/labels-absent.mjs` | a host without the API draws no chip, says "labels unavailable", and does not block writes |

### 5.5 Acceptance

- No new origin; `labelFromOffice` touches only `Office.context`.
- A host without the API is a first-class state, not an error.
- `labels.js` at 100%; the two scenarios pass and are registered.

---

## 6. Order, sizes, and what "done" means

| Phase | Feature | Size | Ships independently | Blocks |
| --- | --- | --- | --- | --- |
| 1 | Explain this selection | ~1 day | yes | nothing |
| 2 | Onboarding | ~1 day | yes | the landing page's install section |
| 3 | Follow the conventions | ~1.5 days | yes | nothing |
| 4 | Plan before the first call | ~2 days | yes | the `meta.plan` verb count test |
| 5 | Sensitivity labels | ~1.5 days | yes | nothing |

Order rationale: explain-selection and onboarding are pure addition over existing verbs and
settings, so they carry the least risk of disturbing the pane coverage work still in flight; the
plan feature is the only one that changes control flow (a turn can now stop), so it goes after the
others are stable; labels are last because they depend on a host API whose absence must be handled
before the positive case is worth building.

### Definition of done, for all five

1. `npm run coverage` at least as high as it is today (94.3% lines) and every new `src/` module at
   100% lines, 100% functions.
2. `node --test` green, including `test/bundle.test.mjs`'s address inventory and the coverage map.
3. One new scenario per feature registered in `test/app-pane.test.mjs` `CASES`, plus the
   `covers:` line naming the app.js ranges it reaches.
4. `docs/` gains: a rule for "labels never call a service", a gotcha for "a contextual Office API
   needs a timeout and an unavailable state", and an instruction for "add a meta verb: verbs.js,
   the count test, the sweep".
5. `TESTFINDINGS.md` gains nothing — a feature is not a finding. If a defect is found on the way, it
   goes there with a reproduction, per that document's own rules.
6. The pane's Network panel, opened after a full pass of all five features, lists exactly one origin:
   the model server.

---

## 7. Non-goals, and the traps worth naming now

- **Not in this plan:** multi-document context, MIP verdicts, cloud history, web search, anything in
  `PIFEATUREANALYSIS.md` §7. Each needs a second origin and is a product decision, not a feature.
- **`Office.context.sensitivityLabels` is preview-shaped.** Availability varies by host and build;
  the plan treats that as normal, and the settings default (`unknownIsRestricted: off`) means a
  host without it behaves exactly as today. Confidence in the exact member name is `[medium]` and it
  is the first thing to verify on real hardware — the probe is in `LANDINGPAGE.md` §2.3.
- **A plan that is wrong is worse than no plan.** The card must render the model's words verbatim
  and must never be generated by the pane from the tool calls it expects; a fabricated plan teaches
  people to distrust the real one.
- **Conventions can be wrong.** A workbook can be *inconsistently* formatted; the 60% rule and the
  "state the mix" fallback exist so the model is told the truth rather than a tidy fiction.
- **Explain-selection must not become a prompt-injection path.** The selection text goes into the
  turn as document content, inside `<document_content>`, exactly as `snapshot` does — the
  `scanPayload` fence in `changeset.js` still applies.
