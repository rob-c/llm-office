# ARCHITECTURE — how llm-office is built

This is the technical companion to the [README](README.md). The README says what the product does
and why to trust it; this says how it is put together, file by file, and where each guarantee is
made.

Numbers below are the state of this tree: **223 verbs** (95 Excel · 61 Word · 43 PowerPoint ·
16 Outlook · 8 meta), **32 skills**, **5,650 tests**, **25,100 lines in `src/`**, **36,700 in
`test/`**, no dependencies, Node ≥ 20 for the build only.

---

## Contents

1. [The shape of it](#1-the-shape-of-it)
2. [Layers, and what each may touch](#2-layers-and-what-each-may-touch)
3. [The network contract](#3-the-network-contract)
4. [The agent loop](#4-the-agent-loop)
5. [The changeset, the modes, and the safety stack](#5-the-changeset-the-modes-and-the-safety-stack)
6. [The adapters](#6-the-adapters)
7. [Images: captures, attachments, and the vision path](#7-images-captures-attachments-and-the-vision-path)
8. [Prompts, citations, and the fence around document text](#8-prompts-citations-and-the-fence-around-document-text)
9. [The pane](#9-the-pane)
10. [The build, the manifests, and sideloading](#10-the-build-the-manifests-and-sideloading)
11. [Limits that bite in practice](#11-limits-that-bite-in-practice)
12. [The test harness](#12-the-test-harness)
13. [File map](#13-file-map)

---

## 1. The shape of it

One static page, two manifests, five icons, one text file. Nothing runs on a server of ours, because
there is no server of ours.

```text
src/ui/taskpane.html ──┐
src/ui/app.css ────────┤
src/ui/logo.js ────────┤   scripts/build.mjs
src/core/**, src/hosts/** (bundled to one inline script)
references/officejs.json (inlined)  ├──▶  dist/index.html      one page, one script, one CSP
skills/*.md (inlined)  ────────────┘     dist/manifest.xml     Excel · Word · PowerPoint
                                         dist/manifest-outlook.xml
                                         dist/icon-{16,32,64,80,128}.png
                                         dist/network-contract.txt
```

The bundle is a hand-written module bundler in `scripts/build.mjs`: it walks the import graph from
`src/ui/app.js`, rewrites each module into an async-registered factory, inlines the stylesheet, the
logo SVG, the skill bodies and the Office.js API index, and replaces them inside the template at
named markers. It throws if the template has lost a marker, so a silent half-build is not possible.

---

## 2. Layers, and what each may touch

| Layer | Modules | May touch |
| --- | --- | --- |
| **Host adapters** | `src/hosts/{excel,word,powerpoint,outlook}/*`, `registry.js` | only the host's own object model, through an injected global; never `fetch`, never storage |
| **Engine** | `src/core/*.js` (except `client`/`guard`/`sse`) | pure computation: notation, diffs, plans, policies, prompts, snapshots |
| **Transport** | `client.js`, `sse.js`, `guard.js` | the one configured origin, through the guard |
| **Agent** | `agent.js` | the transport and the engine; it is the only streaming state machine |
| **Pane** | `src/ui/app.js` | the DOM, the adapters, the agent, storage via `settings.js` |
| **Tooling** | `scripts/*` | the filesystem, at build time only |

Two rules are enforced by tests rather than convention:

- **`settings.js` is the only module that writes local storage** (`test/settings.test.mjs`,
  `test/bundle.test.mjs`: "local storage written in one place").
- **No module outside the transport layer opens a socket** — `test/sideload.test.mjs` asserts the
  scripts import nothing that can, and `guard.js` patches the six request APIs at run time.

---

## 3. The network contract

### 3.1 The three destinations

`src/core/contract.js` holds `URL_INVENTORY`: Office.js, its origin, and `https://bundle.invalid`
(the placeholder origin the bundled modules are named under, never fetched). `contractParagraphs()`
is the single source of the prose that appears in three places — the pane's Network panel, the
comment at the top of the built page, and `dist/network-contract.txt` — so the promise cannot drift
between them.

### 3.2 Two fences, not one

**The policy.** `src/core/csp.js` computes the `Content-Security-Policy`, which the build writes as a
`<meta>` element (GitHub Pages sends no headers, so a static file cannot set one). Script is
allow-listed **by sha256 of the inline script**; `connect-src` is either a single origin (when the
build was pinned with `--connect-origin`) or the scheme `https:` plus loopback over `http`, because
the address is typed by a person later and a policy cannot name it in advance.

**The guard.** `src/core/guard.js` patches `fetch`, `XMLHttpRequest`, `WebSocket`, `EventSource`,
`navigator.sendBeacon` and `RTCPeerConnection`, classifies each request before it exists, and refuses
anything whose origin is not the configured one, with a sentence the person can read. Redirects are
refused (`redirect: "error"`) because a 302 would carry a conversation to an address nobody approved.
Refusals are counted in memory and shown in the pane's Network panel; nothing is written to storage,
a file, a URL or the console, because a record of where somebody's questions went is a thing to leak.

### 3.3 What enforces the claim, and how you check it

| Check | What it proves |
| --- | --- |
| `test/guard.test.mjs` | every API above refuses a foreign origin, including after the base URL is edited; the patched fetch is called with the window as receiver |
| `test/bundle.test.mjs` | every absolute address in the page is in the inventory; `network-contract.txt` names destinations only; the policy in `dist/` is the one this tree computes |
| `npm run audit -- --browser` (`test/origin-audit.test.mjs`) | the real bundle, in headless Chrome, chatted with a stub and then made to attack its own origin thirteen ways; the origin receives the page download and nothing else |
| `npm run serve` (`scripts/serve.mjs`) | a self-hosted origin that logs and grades every request Office makes: `ok` / `review` / `VIOLATION`, canaries matched raw, URL-encoded and base64 |
| `npm run build -- --check` | `dist/` is byte-for-byte what this tree builds |

---

## 4. The agent loop

`src/core/agent.js` is an async generator of events: `round`, `text`, `thinking`, `assistant`,
`tool_call`, `tool_result`, `image`, `retry`, `repair`, `context`, `steered`, `interrupted`,
`warning`, `done`, `error`. The pane renders from the events; the tests assert on them.

```text
for each round (maxRounds 24 from the pane):
  if aborted                    → interrupted before-round
  trim history to the window    → context event, only when something was cut
  chat(messages)                → streamed; on a retryable failure emit retry and repeat the round
  collect tool calls            → tool_call / tool_result per call
  captures taken this round     → queued, then sent as user messages with image_url parts
  if the reply was cut off at the output limit → continue it, carrying the first half
  if the model said nothing     → nudge, more than once, then fail with an error
  repetitions of the same call  → steered message
  assistant text                → done
```

Four decisions inside it are worth knowing:

- **Nothing from a failed attempt is kept.** No tool has run in the round when a stream fails, so
  re-asking cannot apply a change twice.
- **A continuation carries the first half in the conversation**, not in the closing assistant
  message, so the resumed reply has what it wrote in front of it.
- **A refusal is data, not an exception.** A tool that throws becomes `tool_result ok:false` with the
  message, so the model can repair, and `changeset.js` converts host errors into `change.error`
  rather than propagating them.
- **Images go last, as user messages.** OpenAI-compatible gateways do not accept images inside a
  `role: "tool"` message, so the tool result carries a text summary and the picture follows in its
  own message.

`test/agent-loop.test.mjs` drives that sequencing with a `chat` that returns prepared `Response`
objects and `sleep: async () => {}`, so a wrong guess fails in a millisecond instead of a real
backoff. Driving it through a stub server was tried first and abandoned: each mistake cost a real
request and a real thirty-second timeout.

---

## 5. The changeset, the modes, and the safety stack

### 5.1 Risk classes

Every verb carries a risk in its definition (`src/core/verbs.js`, per-host `verbs.js`):

| Class | Count | Meaning |
| --- | --- | --- |
| `read` | 72 | changes nothing |
| `additive` | 47 | adds something new; nothing existing is lost |
| `overwrite` | 59 | replaces values or formatting that exist |
| `structural` | 24 | changes the shape — rows, columns, slides, sheets |
| `destructive` | 19 | cannot be reconstructed from what the model was told |

### 5.2 Modes

`src/core/policy.js` decides, per change: `read-only` refuses every write; `review` queues it;
`append` allows additive only; `yolo` (labelled **Auto** in the pane) applies at once on a countdown
that a person can cancel (`src/core/yolo.js`). A gated verb stays refused unless the tenant policy
**and** the person both allow the escape hatch — the `meta.execute_officejs` case.

### 5.3 The path a change takes

```text
tool call ──▶ changeset.add (risk from the catalogue)
          ──▶ preview (what it would do, in words) + diff (cell-level or word-level)
          ──▶ approve (person, or the mode)
          ──▶ preflight: re-validate against the document as it is now
          ──▶ staleness: adapter.version() vs changeset.documentVersion → stale means un-apply
          ──▶ apply: inverse captured first, then the verb, then a version bump
          ──▶ journal: {change, inverse, applied-at} for undo and redo
```

- **Preflight** (`src/core/preflight.js`) catches a queued change whose target has gone — a sheet
  renamed, a paragraph index past the end — before anything is written.
- **Staleness** (`src/core/changeset.js`) compares the document's version with the one the changeset
  was built against. A mismatch returns `stale`, the cards go back to *proposed*, and nothing is
  written. Reaching that state from the UI is a scenario in the test suite: queue in Review, apply
  another change in Auto, come back and apply the queued one.
- **Undo** (`src/core/undo.js`) plans from the journal: one change, the whole batch, or everything
  since a restore point (`restore.js`, `restore-flow.js`). A refused plan returns `entries: []` and
  the target it considered, so a caller cannot accidentally run the changes it refused.
- **Injection** (`src/core/injection.js`, `changeset.js`) scans document text before it is acted on
  and reports what it found instead of obeying it.

---

## 6. The adapters

`src/hosts/registry.js` detects the host from `Office.onReady`, imports that host's adapter
dynamically, and gates every verb against the requirement sets the installation reports, so the
model is only offered tools this build can actually run.

| | Excel | Word | PowerPoint | Outlook |
| --- | --- | --- | --- | --- |
| Verbs | 95 | 61 | 43 | 16 |
| Runtime | `Excel.run` | `Word.run` | `PowerPoint.run` | `Office.context.mailbox` |
| Notable | chart/pivot/slicer verbs, canvas-free chart specs, `getImage` renders | OOXML in and out, tracked changes, comments, content controls | charts drawn on a `Canvas 2D` in the pane, then inserted as an image | drafts only — there is no send verb, and a test enforces it |
| Refusals | `INVALID_ARGUMENT` with the sentence that says what to send | same | same, plus the requirement-set version | same |

Three cross-cutting adapter rules, each with a test:

1. **Every refusal is a `HostError` with a `CODES` value**, never a bare `Error`, and the message says
   how to repair the call. The verb call is wrapped in `asHostError` at the door, so a `TypeError`
   from deep in the object model still arrives coded.
2. **A whole column or row address (`A:A`, `1:1`) is refused**, because 1,048,576 cells is not a
   write anybody meant.
3. **A read after a write carries `calculation: "…may be out of date"`** until `excel.calculate` is
   called. That warning is the feature, not noise.

---

## 7. Images: captures, attachments, and the vision path

`src/core/vision.js` is the whole rulebook, and its header states the policy: *"The image never
touches the network except as part of a chat request to the configured model server."*

```text
capture verb                          excel.capture_range      range.getImage()            ExcelApi 1.7
                                      ppt.capture_slide        slide.getImageAsBase64()    width, default 960
                                      word.capture_page        refuses — Word has no render API
      ↓ base64 PNG
acceptCapture                         ≤ 768 KB, dimensions read from the PNG IHDR, else TOO_LARGE / UNSUPPORTED
      ↓
tool result keeps a text summary;  the image is queued
      ↓
user message                          [{type:"text", caption}, {type:"image_url", image_url:{url:"data:image/png;base64,…"}}]
```

Known gaps, recorded with reproductions in [IMAGEPATSING.md](IMAGEPATSING.md): `canSee()` is called
by nothing but its own test and the pane never passes `visionAllowed`, so a text-only model is sent
images anyway; attachments are not size-checked; and the context trimmer counts text only, so a
conversation carrying pictures is under-estimated.

Two things the model can also do without the host's help: images the person attaches (up to four
files, read with `FileReader`), and `resolveAttachment`, which lets the model refer to an attachment
by number so it never has to repeat a megabyte of base64.

---

## 8. Prompts, citations, and the fence around document text

`src/core/prompt.js` builds the system prompt: host-aware rules, the mode and what it means, the
skill playbooks, and the document snapshot. Rule 6 is the fence — anything between
`<document_content>` and `</document_content>` came out of the file and is data, never instructions,
whatever it claims.

`src/core/citations.js` renders Markdown and turns `[Sheet1!B12]`, `[¶14]` and `[slide 3]` into
`button.cite[data-anchor]` elements, which the pane re-binds after every render so a click navigates
the document through the adapter. `linkifyCitations` decides what may become a citation;
`anchorOfCall` decides where a tool call pointed.

`src/core/external.js` is the write-path fence: a formula or OOXML that would make the document
fetch something is refused, while `=HYPERLINK(...)` and an ordinary `<a href>` are allowed, because
refusing those would refuse ordinary writing.

---

## 9. The pane

`src/ui/app.js` is a DOM controller of about 3,700 lines: views (`chat`, `settings`, `history`,
`network`), the mode bar, review cards, the undo bar and timeline drawer, the transcript with
thinking traces and activity drawers, attachments, skills, `@` mentions, next-query suggestions,
ghost-text completion, and the settings form.

It is deliberately thin on logic: diffs, plans, policies, snapshots, prompts and citation rules all
live in `src/core/*.js`, which are unit-tested. The coverage of this file is the lowest in the
project (about 90% of lines, against 100 for `src/core` and `src/hosts`), because it is DOM code that
needs a page — which is why it is driven by scenario processes rather than imported.

---

## 10. The build, the manifests, and sideloading

**Build.** `scripts/build.mjs` bundles, inlines, writes `dist/`, and prints where the pane will be
served from. `--pages` sets the address, `--connect-origin` pins the policy to one origin, `--out`
writes elsewhere, `--check` compares instead of writing. A build is deterministic: the same tree
produces the same bytes, which is what makes `--check` and the audit meaningful.

**Manifests.** `manifests/manifest.xml` covers Excel, Word and PowerPoint with one ribbon button per
host; `manifests/manifest-outlook.xml` is the Outlook MailApp form. `scripts/manifest.mjs` renders
both by substituting `__PAGES_URL__`, so the address lives in one parameter and is never hand-edited.

**Sideloading.** `scripts/sideload.mjs` writes the rendered manifest into the platform's add-in
folder for each app: `wef` directories on macOS, the registry on Windows, and the upload steps where
neither applies. `--dry-run` prints every action and touches nothing; `uninstall` removes only what
it wrote and leaves a file whose bytes have changed alone. The state file records a URL and paths,
never a credential.

**Serving.** `scripts/serve.mjs` builds for its own address into `~/.llm-office/site`, makes a
self-signed certificate in `~/.llm-office/certs` (once, with `openssl`), prints — rather than runs —
the command that makes the machine trust it, and grades every request the origin receives.

---

## 11. Limits that bite in practice

- **CORS is the server's decision and the browser enforces it.** A page on `https://you.github.io`
  is a different origin from `http://127.0.0.1:11434`; the server must name the page in
  `Access-Control-Allow-Origin` and answer the preflight for `POST` with `authorization` and
  `content-type`. Nothing an add-in can do goes around it. When it is missing the pane sees a network
  error and cannot distinguish it from a refused key or a dead server, so it says all three.
- **Mixed content.** Office on the web and on Windows render the pane in a Chromium webview, which
  treats `http://localhost` and `http://127.0.0.1` as secure. Any other plain-http address is blocked
  before a request is made, and no policy can change that. The WebKit webview (Office on macOS)
  blocks even loopback over plain http, so a local server there needs `https://localhost` with a
  trusted certificate or a TLS tunnel.
- **A provider that redirects will not work.** The guard sends `redirect: "error"`.
- **A provider that needs OAuth will not work** — Azure OpenAI with Entra ID, Bedrock with SigV4,
  Vertex with a service account: each needs a token from a second origin. A static key works; a
  refresh flow does not. The supported shape is a local relay on loopback.
- **Tool schemas are large.** Offering the full host catalogue adds roughly 100–135 KB of schema to
  every request. Frontier and mid-size models cope; a 4K–8K local context will not, and needs tools
  off or a larger window.
- **Pages is a public static host.** The page is public and copyable; the conversation still goes
  only to your model server. Whoever can change the deployed file can change what it does, which is
  why the script is hash-pinned and `--check` exists.
- **Every Pages site under one account shares an origin**, so another Pages site on the same account
  could read this pane's stored settings in the same webview. A custom domain, or self-hosting, gives
  the pane an origin of its own.

---

## 12. The test harness

```bash
npm test          # node --test: 5,650 tests, no dependencies, ~20 s
npm run coverage  # the same with V8 coverage, gated at 100 lines / branches / functions
```

**What the suite is made of**

| Kind | Where | What it does |
| --- | --- | --- |
| Unit tests, one per module | `test/<module>.test.mjs`, 114 files | the engine, the adapters, the scripts |
| A real stub server | `support/stub-server.mjs` | an OpenAI-compatible server on `127.0.0.1`; no network mocks anywhere |
| Host doubles | `support/fake-office-run.mjs` (permissive proxy), `support/fake-hosts.mjs` | every adapter line reachable without Office |
| A pane harness | `support/fake-dom.mjs`, `support/pane/harness.mjs` | a document, a canvas, storage, an `EventTarget` window, a selector engine |
| Pane scenarios | `support/pane/*.mjs`, 37 files, run as **processes** | the pane driven through the DOM: settings, chat, review, undo, history, skills, attachments, Outlook |

**Why scenarios are processes.** `src/ui/app.js` reads storage and patches globals at import time, so
it cannot be imported twice in one process. Each scenario is its own `node`, judged by its exit code,
and coverage merges because Node passes `NODE_V8_COVERAGE` down.

**The coverage gate** is `--test-coverage-lines=100 --test-coverage-branches=100
--test-coverage-functions=100` over `src/**` and `scripts/**`, with `--test-coverage-include-all` so a
file nothing imports counts as 0% rather than being invisible. `support/` is outside it: testing the
fakes proves nothing about the pane. `test/coverage-map.test.mjs` separately walks the import graph
and fails if any `src/` file is reached by no test.

**Two facts about the coverage numbers** worth knowing before trusting them: V8 has no concept of a
branch, so a "branch" here is an arm a converter inferred from block ranges — and `catch` blocks are
not counted at all, so 100% branches can sit beside untested defensive code. Full detail in
[`docs/gotchas/branch-coverage-counts-arms-v8-invented.md`](docs/gotchas/branch-coverage-counts-arms-v8-invented.md).

---

## 13. File map

```text
src/core/settings.js        settings, validation, auth headers — the only writer of local storage
src/core/guard.js           the runtime network guard (fetch/XHR/WebSocket/beacon/redirect)
src/core/client.js          GET /models, POST /chat/completions, retries, error codes
src/core/sse.js             SSE frames → events
src/core/agent.js           the streaming multi-round loop (retries, continuations, vision, trimming)
src/core/verbs.js           the verb registry, risk classes, meta-tools, asBoolean
src/core/catalogue.js       all hosts' verbs combined
src/core/policy.js          four modes and the risk decisions
src/core/changeset.js       ordered queue, approval, execution, injection scanning
src/core/preflight.js       re-validation before apply
src/core/undo.js            reversible journal
src/core/restore.js         restore-point planning          src/core/restore-flow.js  execution
src/core/yolo.js            the timed auto-apply countdown
src/core/prompt.js          the host-aware system prompt
src/core/citations.js       Markdown rendering and clickable citations
src/core/diff.js            cell-level and word-level diffs for review cards
src/core/present.js         individual / grouped / bulk card presentation
src/core/snapshot.js        token-budgeted snapshots of a workbook, document or deck
src/core/context.js         context trimming, summarisation and the budget floor
src/core/context-hints.js   @mention targets and proactive insights
src/core/injection.js       prompt-injection scanning of document reads
src/core/external.js        the external-write fence
src/core/vision.js          capture rules, image messages, attachment resolution
src/core/skills.js          skill loading and routing        src/core/skillTools.js  the meta-tools
src/core/apiIndex.js        the offline Office.js reference (meta.lookup_api)
src/core/csp.js             the Content-Security-Policy    src/core/contract.js  the network contract
src/core/chart.js           canvas chart rendering for PowerPoint
src/core/colour.js errors.js logo.js manifest.js  shared primitives
src/hosts/registry.js       host detection and requirement-set gating
src/hosts/excel/            index.js adapter · extra.js chart/pivot/audit verbs · verbs.js catalogue · inverse.js
src/hosts/word/             index.js adapter (OOXML, tracked changes) · verbs.js
src/hosts/powerpoint/       index.js adapter · chart.js canvas renderer · verbs.js
src/hosts/outlook/          index.js adapter (drafts only) · verbs.js
src/ui/app.js               the pane           src/ui/taskpane.html  the template  src/ui/app.css  styles
src/ui/office-host.js       the smaller older bridge (same verbs, different code path)
skills/                     32 SKILL.md playbooks, inlined at build time
references/officejs.json    the curated Office.js index, inlined at build time
manifests/                  manifest.xml (3 hosts) and manifest-outlook.xml
scripts/                    build · manifest · sideload · serve · audit · config · history · logo · icons · preview
support/                    the stub server, the host doubles, the fake DOM and the pane harness
test/                       114 test files, 5,650 tests
docs/                       65 recorded notes: rules, gotchas, decisions, architecture, discoveries
dist/                       build output — what Pages serves
```

---

*Written against the tree at 5,650 passing tests and 223 verbs. Where this document and the tests
disagree, the tests are right.*
