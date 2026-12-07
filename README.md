<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/logo-lockup-dark.svg">
  <img src="assets/logo-lockup.svg" alt="llm-office" width="244" height="80">
</picture>

### An Office assistant that brings its own model.

A task pane for **Excel, Word, PowerPoint and Outlook** that turns plain English into real Office
edits — **223 native verbs** — using **any OpenAI-compatible server you name**, with no account, no
proxy, no telemetry, and no server of ours anywhere in the path.

```text
223 verbs · 4 hosts · 32 skills · 0 dependencies · 0 services of ours · 1 destination after load
```

It is one static HTML file. Office downloads it; from then on it talks to your model server and
nothing else — a claim the shipped page enforces in code, and that three separate checks let you
verify yourself.

```text
  ┌──────────────────────────────────────────────────────────────────────────────┐
  │                    YOUR LAPTOP   Excel · Word · PPT · Outlook                │
  │                                                                              │
  │   llm-office task pane — one static page, one hash-pinned script             │
  │     223 verbs · review cards · undo journal · skills · citations · guard     │
  └───────────────┬──────────────────────┬──────────────────────┬────────────────┘
                  │ 1. download once     │ 2. Office.js         │ 3. your model server
                  ▼     (nothing back)    ▼    (host runtime)    ▼    GET /models
  ┌───────────────────────────┐  ┌──────────────────────┐  ┌──────────────────────────┐
  │ static host               │  │ Microsoft's CDN      │  │ Ollama · LM Studio       │
  │ GitHub Pages or localhost │  │ appsforoffice.       │  │ llama.cpp · vLLM         │
  │ page · manifest · icons   │  │ microsoft.com        │  │ OpenAI · OpenRouter ·    │
  │ network-contract.txt      │  │                      │  │ your corporate gateway   │
  └───────────────────────────┘  └──────────────────────┘  └──────────────────────────┘
```

---

## Why this exists

Every other way of getting a model into a spreadsheet asks you to give something up. This one is
built around not doing that.

| | |
| --- | --- |
| **Your model, not ours** | Any OpenAI-compatible endpoint: llama.cpp on the laptop, LM Studio, Ollama, vLLM, a hosted API, or the gateway your employer already runs. Bearer, basic or custom-header auth. No vendor account, no key of ours, no model we chose. |
| **Real edits, not pasted text** | 223 verbs over the native Office object model — formulas, formats, pivots, slicers, tracked changes, comments, content controls, layouts, speaker notes, mail drafts. The model calls tools; it does not dictate paragraphs for you to paste. |
| **Nothing leaves without you seeing it** | Four modes (Read · Review · Append · Auto), per-change risk classes, a typed-DELETE gate on the 19 destructive verbs, preflight re-validation, stale detection, and an undo journal with recorded inverses. |
| **One destination after load** | After the page downloads, the only origin it can reach is the model server in your settings. Enforced by a runtime guard *and* a policy that allow-lists one script by hash. The pane's Network panel counts every refusal. |
| **Verifiable, not asserted** | `npm test` loads the real bundle in headless Chrome, plants a canary key and prompt, attacks the page's own origin thirteen ways, and fails if a single byte reaches it. `npm run audit -- --url …` proves Pages serves the bytes you audited. |
| **Runs where you already work** | Excel, Word, PowerPoint and Outlook, desktop and web, from one manifest pair. Self-host it, or publish it to Pages with one push. |

---

## Quick start

```bash
npm test                       # builds the bundle in a temp dir and runs every check (5,650 tests)
npm run build                  # writes dist/: one page, the manifests, the icons, the contract
npm run build -- --pages https://you.github.io/llm-office/
npm run build -- --check       # dist/ must equal what this tree builds
npm run sideload -- install --url https://you.github.io/llm-office/   # into Excel, Word, PowerPoint, Outlook
```

No dependencies, no bundler, no compile step. Node 20+ is needed for the build and the tests only —
**the add-in itself needs no Node at run time**.

Then open the pane and type your server's base URL in Settings: `http://127.0.0.1:11434/v1` for
Ollama, `http://127.0.0.1:1234/v1` for LM Studio, or `https://…/v1` for a hosted API. **List models**
to prove the connection before you save.

To publish: push to `main`. `.github/workflows/pages.yml` tests, checks `dist/`, rebuilds it for your
Pages address and deploys it with `actions/deploy-pages`; set Pages → Source to *GitHub Actions*.
The pane is then at `https://<user>.github.io/<repo>/`.

---

## What it does

**Excel (95 verbs)** — read ranges, tables, charts, pivots, slicers, conditional formats, filters and
named ranges; write values and formulas, append rows, fill down, sort, dedupe, merge, group, freeze,
protect, autofit; create charts, pivots and slicers; audit with `inspect_formulas`, `dependency_map`,
`compare_ranges`, `clean_range`, `find_errors`, `trace`, `goal_seek`, `summarize_column`.

**Word (61 verbs)** — paragraphs, tables, styles, fields, TOC, bookmarks, footnotes and endnotes,
headers and footers, content controls, images and hyperlinks; comments written, replied to and
resolved; tracked changes listed, accepted and rejected; raw OOXML in and out; `apply_redline_diff`,
`review_matrix`, `document_audit`.

**PowerPoint (43 verbs)** — slides, layouts, shapes, tables, notes, theme and geometry; KPI callout
cards, card grids, process flows and timelines drawn from primitives; alignment, sizing and
typography normalisation; `deck_audit`, `export_rehearsal_script`.

**Outlook (16 verbs)** — read the open message or appointment, its attachments and categories; write
subject, body, recipients and meeting details; audit a draft. **Nothing is ever sent:** writes open a
pre-filled draft and a person presses Send.

Plus **8 meta-tools**: skills list/load/suggest, `ask_person`, `lookup_api` (an offline Office.js
reference), `changeset_preview`, `plan`, and `execute_officejs` — gated off unless both the
organisation and the person allow it.

---

## The safety stack

A model editing a real workbook needs more than a good prompt. This is what stands between the two:

```text
   model proposes ──▶ risk class ──▶ policy ──▶ review card ──▶ preflight ──▶ apply ──▶ undo journal
                     read                read-only   preview +      re-validate      inverse
                     additive            review      diff + why     staleness        recorded
                     overwrite           append                                     before the
                     structural          auto                                        first byte
                     destructive (19)    └─ typed DELETE to unlock
```

- **Modes** — Read (never writes), Review (every change waits, with a diff), Append (additive
  changes only), Auto (applies at once, on a visible countdown you can cancel).
- **Risk classes** on every verb, and the nineteen destructive ones require the word `DELETE` typed
  into the card before Apply unlocks.
- **Preflight and staleness** — a queued change is re-validated against the document as it is now;
  if anything moved underneath it, the cards return to *proposed* instead of writing over a change
  nobody reviewed.
- **Undo that is really undo** — every change records its inverse before it runs; single, batch and
  "everything since a restore point" all replay through the adapter, not through a keyboard macro.
- **A fence on document text** — read content is wrapped in `<document_content>` and scanned for
  instruction-shaped payloads before it reaches the model; the model is told it is data, never
  instructions.

---

## How it compares

Claims here are about shape, not about any named product. If a table says "typical", it means the
common shape of that kind of tool — check it against whatever you are evaluating.

| | A chat add-in that pastes answers | A vendor copilot | A VBA/Python script | **llm-office** |
| --- | --- | --- | --- | --- |
| Where the model runs | vendor cloud | vendor cloud | whatever the script calls | **any server you name, including this laptop** |
| What it can change | the selection, as text | the vendor's supported objects | whatever the script implements | **223 verbs over the native object model** |
| Per-change review | no | limited | no | **diff + risk class + typed DELETE** |
| Undo of the model's edits | editor undo | editor undo | no | **journal with recorded inverses** |
| Data path after load | vendor's endpoints | vendor's endpoints | varies | **one origin: your model server** |
| Account required | yes | yes, plus a licence | no | **no account at all** |
| Verifiable by you | no | no | yes, if you read it | **tests, origin audit, Network panel, `--check`** |

The honest limitation of that row of asterisks: this tool cannot reason across several documents at
once, has no cloud history, no web search, no sensitivity-label enforcement from a service, and no
sentence-aware editor. [PIFEATUREANALYSIS.md](PIFEATUREANALYSIS.md) sets out exactly which of those
are missing because they would require a second network origin, and what a compliant alternative
looks like.

---

## Proof, instead of a logo wall

There is no social proof in this repository — no user counts, no testimonials — because there is
nothing to measure yet. What there is instead is work you can run in the next five minutes:

```bash
npm test                                    # 5,650 tests, no dependencies, ~20 s
npm run coverage                            # gated at 100% lines, branches and functions
npm run build -- --check                    # dist/ is exactly what this tree builds
npm run audit -- --browser                  # the real bundle in headless Chrome, attacked
npm run audit -- --url https://you.github.io/llm-office/   # Pages serves the bytes you audited
```

- **5,650 tests** built on a real OpenAI-compatible stub server on `127.0.0.1` — no network mocks.
- **The origin audit** loads the shipped page with a canary key and prompt, lets it chat with a stub
  model, then makes the page attack its own origin thirteen ways (fetch, POST, XHR, beacon, socket,
  event stream, image, stylesheet, script, frame, form, data URL, window). It passes only if the
  model got the canary and the origin got nothing but the page download.
- **The pane's Network panel** shows the origins contacted this session and every refusal, from the
  guard's own memory.
- **`dist/` equality** — the file you serve is byte-for-byte the file this repository builds.

---

## Network destinations and what is unverified

The shipped page can reach exactly three addresses, and the built `network-contract.txt` beside it
says so in the pane's own words:

1. **The host it was downloaded from** — GitHub Pages, or `localhost` when you self-host. It receives
   the page, the icons and the manifest, and nothing afterwards.
2. **Microsoft's Office.js** — `https://appsforoffice.microsoft.com/lib/1.1/hosted/office.js`, plus the
   files it fetches from that same origin (`https://appsforoffice.microsoft.com`) as it starts. Office
   will not run an add-in without its runtime, and it is the only software in the pane not built here.
3. **The base URL in your settings, and only that** — `GET {base}/models`, `POST {base}/chat/completions`.

The page also names `https://bundle.invalid`, a placeholder origin the bundled modules are named
under; it is never fetched. The manifest carries one parameter, the Pages address
(`https://<user>.github.io/<repo>/` by default, or whatever `--pages` was given).

**What is not verified here.** Office itself talks to Microsoft; nothing in this repository measures
what the Office application sends. The host sees the download request, as any web server does. What
your model server does with what it receives is its operator's business. And whoever can change the
deployed file can change what it does — which is why the script is pinned by hash in the page's own
policy, and why `npm run build -- --check` exists.

Full detail, including the CORS and mixed-content rules that decide whether a local server is
reachable at all: [ARCHITECTURE.md §3](ARCHITECTURE.md#3-the-network-contract).

---

## Documentation

| File | What it is |
| --- | --- |
| [ARCHITECTURE.md](ARCHITECTURE.md) | How it is built: layers, the contract, the agent loop, the changeset, the adapters, the build, the test harness |
| [TESTFINDINGS.md](TESTFINDINGS.md) | The work list: defects found, with a reproduction each, and the rules this document follows |
| [PIFEATUREANALYSIS.md](PIFEATUREANALYSIS.md) | What this has against comparable Office assistants, and which features the one-origin policy forbids |
| [FEATUREPLAN.md](FEATUREPLAN.md) | The next five features, designed to add no network origin |
| [LANDINGPAGE.md](LANDINGPAGE.md) | Telling an Office add-in frame from a browser, and what a public landing page should say |
| [IMAGEPATSING.md](IMAGEPATSING.md) | How captures reach a vision model, and what is wrong with that path today |
| [`docs/`](docs/) | 65 recorded notes: rules, gotchas, decisions, architecture |

---

## The real-world limits

- **CORS is the server's decision.** A page on `https://you.github.io` is a different origin from
  `http://127.0.0.1:11434`, so your server must allow it and answer the preflight. When it is
  missing, the pane cannot tell that from a refused key or a dead server, and says all three.
- **Mixed content** blocks plain `http://` from an https page except on loopback; the WebKit webview
  on macOS blocks even that. Use `https://localhost` with a trusted certificate, or a TLS tunnel.
- **Tool schemas cost tokens** — roughly 100–135 KB per request with tools on. Small-context local
  models need a bigger window, or document tools off.
- **GitHub Pages is a public static host.** Treat the page as public and the conversation as going to
  your model server. Do not put anything regulated on it; self-host instead.

The full list, with the browser behaviour behind each: [ARCHITECTURE.md §11](ARCHITECTURE.md#11-limits-that-bite-in-practice).

---

## Licence and credit

llm-office is by Robert Currie <rob.currie@ed.ac.uk>. You may use, change and redistribute it under
the terms in [`LICENSE`](LICENSE): a permissive grant in the style of the MIT licence, with two
conditions added, which apply to every fork, re-make, re-hash, port and directly inspired work.

- **Thank the author** — the work's README, and anywhere it lists credits, must thank
  `Robert Currie <rob.currie@ed.ac.uk>` by that name and address.
- **Keep the logo** — the llm-office logo stays, unaltered in shape and colour, in the README and
  somewhere in the user interface. [`assets/logo-recipe.md`](assets/logo-recipe.md) has its exact
  construction.

Neither condition lets a derived work suggest that the author endorses or maintains it. `LICENSE`
is the text that counts; this section is a summary.
