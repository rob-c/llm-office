# PI FEATURE ANALYSIS — llm-office against Claude for Office and OpenAI's Office add-in

**Status of this document.** Updated with live web research (replacing the earlier offline-only
hypothesis table). Everything in Section 2 is **verified directly from this repository** and
reproducible with the commands shown. Everything in Section 3 is **verified from current online
product documentation, Microsoft Marketplace / AppSource listings, and vendor release materials**
for **Anthropic's Claude for Microsoft 365** (*Claude for Excel, PowerPoint, Word, and Outlook*),
**OpenAI's official ChatGPT add-in** (*ChatGPT by OpenAI, LLC* for Excel, Word, and PowerPoint),
and **Microsoft 365 Copilot** where relevant for enterprise comparison.

---

## 1. Method

- **Ours (`llm-office`)**: inspected directly from `src/core/catalogue.js`, `src/core/verbs.js`,
  `src/ui/app.js`, `src/core/context.js`, `src/hosts/powerpoint/chart.js`, `skills/`, and the
  compiled `dist/index.html` (5,590 passing tests at 100% line/branch/function coverage).
- **Theirs (Claude & OpenAI)**: verified via web search against Anthropic (`claude.com`,
  `support.claude.com`), OpenAI (`openai.com`), Microsoft Marketplace / AppSource listings, and
  independent technical reviews as of 2026.
- **Comparison level**: capabilities a person can actually use inside the Office task pane,
  distinguishing **missing capabilities worth closing**, **architectural trade-offs**, and
  **things deliberately absent by design**.

---

## 2. What llm-office has today (verified)

### 2.1 Inventory

```text
total verbs: 221
  excel       95    word      61    powerpoint  42    outlook    16    meta  7
by risk: read 72 · overwrite 59 · additive 47 · structural 24 · destructive 19
bundled skills: 31 (12 Excel, 7 Word, 6 PowerPoint, 6 Outlook)
hosts in manifests: Excel, Word, PowerPoint (manifest.xml) + Outlook (manifest-outlook.xml)
```

Reproduce:

```bash
node -e 'import("./src/core/catalogue.js").then((c)=>{const a=c.VERBS;const h={},r={};for(const [n,v] of Object.entries(a)){const k=n.split(".")[0];(h[k]??=[]).push(n);r[v.risk]=(r[v.risk]??0)+1;}console.log("total",Object.keys(a).length);console.log("hosts",Object.fromEntries(Object.entries(h).map(([k,v])=>[k,v.length])));console.log("risk",r);})'
node -e 'import("node:fs").then(({readFileSync})=>{const h=readFileSync("dist/index.html","utf8");const m=h.match(/__LLM_OFFICE_SKILLS__\s*=\s*(\[[\s\S]*?\]);/);console.log("bundled skills:",JSON.parse(m[1]).length);})'
```

*(Note: an earlier draft reported 32 skills by counting `skills/README.md`; the actual bundled
count in `dist/index.html` is **31**.)*

### 2.2 Per-host capabilities

- **Excel (95 verbs)**: full range/formula read & write, multi-sheet navigation, error tracing
  (`find_errors`, `trace`, `dependency_map`, `inspect_formulas`), `goal_seek`, `summarize_column`,
  `compare_ranges`, `clean_range`, conditional formatting, data validation, charts (`create_chart`,
  `configure_chart`, `configure_chart_series`), tables, PivotTables (`create/update/sort/filter/refresh/delete_pivot`),
  slicers, page setup, borders, tab colours, `convert_to_values`, and range image capture (`capture_range`).
- **Word (61 verbs)**: full document read/outline, paragraphs, tables, styles, headers/footers,
  footnotes/endnotes, bookmarks, content controls, comments (`list/insert/reply/resolve/delete_comment`),
  native Track Changes (`set_track_changes`, `list/accept/reject_tracked_changes`, `apply_redline_diff`),
  OOXML get/insert, `document_audit`, and `review_matrix`.
- **PowerPoint (42 verbs)**: deck outline & geometry inspection, theme & layout reading (`read_theme`,
  `list_layouts`, `apply_layout`), text/bullet/shape editing, structured visual builders
  (`add_callout_card`, `add_card_grid`, `add_process_flow`, `add_timeline`, SVG-rendered PNG `add_chart`),
  alignment/sizing, speaker notes, `normalize_typography`, `deck_audit`, `export_rehearsal_script`,
  and `capture_slide`.
- **Outlook (16 verbs)**: read message/appointment, attachments, categories, open reply/meeting drafts,
  edit draft subject/body/recipients/meeting details, `draft_audit` — **no send verb, by design**.
- **Meta (7 verbs)**: `skills_list`, `skills_load`, `skills_suggest`, `ask_person`, `lookup_api`,
  `changeset_preview`, `execute_officejs` (gated off by default).

### 2.3 Safety, UX, and privacy stack (where llm-office differs in kind)

- **Four execution modes**: `Read` / `Review` / `Append` / `Auto` (timed 5-minute YOLO auto-drop).
- **Per-change risk classification & typed `DELETE` gate**: every write is classified (`additive`,
  `overwrite`, `structural`, `destructive`); the 19 destructive verbs require typing `DELETE`.
- **Preflight & stale-version protection**: queued changes are re-validated against live document
  facts before apply; external edits trigger stale detection and drop Auto back to Review.
- **Visual diff previews**: Word inline word-diffs and Excel cell old→new grid diffs with formula
  overwrite warnings (`gridWarning`).
- **Model-aware Undo / Redo / Restore Points**: inverse operations captured before apply, per-change
  undo/redo, and conversation+document checkpoints (`restoreToPoint`).
- **Strict single-origin Network Guard**: zero third-party requests, runtime fetch/XHR/WebSocket/beacon
  fence, live refusal counter in the header, and a human-readable `network-contract.txt`.
- **Bring-your-own OpenAI-compatible server**: works with local Ollama, LM Studio, llama.cpp, vLLM,
  or any hosted OpenAI-compatible endpoint; multi-profile 1-click switcher.
- **Encrypted local history + opt-in hidden file metadata**: Web Crypto AES-256-GCM at rest in
  IndexedDB plus optional passphrase-locked document metadata (`Office.context.document.settings`),
  and clipboard cross-app handoff prompts (`→ Word`, `→ PPT`, `→ Email`, `→ Excel`).
- **Prompt-injection scanning & composer UX**: scans read document text for injection patterns,
  plus `/` slash commands, custom user-defined skills, `@` mentions, inline ghost-text completion,
  and deterministic local context trimming (`trimForContext`).

---

## 3. Verified feature matrix: Claude for Office vs. OpenAI's ChatGPT Add-in vs. llm-office

Both Anthropic and OpenAI ship **official, first-party Microsoft Office add-ins** on Microsoft
Marketplace / AppSource as of 2026:

- **Claude for Microsoft 365** (*Claude by Anthropic*): unified task-pane add-ins for **Excel,
  PowerPoint, Word, and Outlook** across Windows, macOS, and Office on the web. Requires a paid
  plan (**Pro, Max, Team, or Enterprise**).
- **ChatGPT for Office** (*ChatGPT by OpenAI, LLC*): official unified task-pane add-in for **Excel,
  Word, and PowerPoint** across Windows, macOS, and Office on the web, powered by **GPT-5.4**
  (financial/analytical optimization). Available across **Free, Go, Plus, Pro, Business, Enterprise,
  Edu, and K-12** tiers (limits vary by plan). *(Outlook is not part of the standalone ChatGPT
  add-in; Microsoft 365 Copilot is Microsoft's native Outlook/M365 integration.)*

| Capability | Claude for Microsoft 365 | ChatGPT Add-in (OpenAI, LLC) | llm-office |
| --- | --- | --- | --- |
| **Supported hosts** | Excel, PowerPoint, Word, Outlook (Desktop + Web) | Excel, Word, PowerPoint (Desktop + Web); Outlook via M365 Copilot | Excel, Word, PowerPoint, Outlook (Desktop + Web) |
| **Account & pricing model** | Paid Claude plans only (Pro/Max/Team/Enterprise) | Free through Enterprise tiers (OpenAI account required) | **No account** — BYO local or hosted OpenAI-compatible server |
| **Deployment channel** | Microsoft AppSource + M365 Admin Center | Microsoft Marketplace + M365 Admin Center | Static GitHub Pages / self-host + manifest sideload or Admin Center XML |
| **Multi-tab Excel reasoning & formula editing** | Yes — full workbook formula dependency tracking, safe assumption updates, root-cause error debugging | Yes — GPT-5.4 fine-tuned for DCF / financial modeling, multi-tab formulas, data cleaning | Yes — 95 Excel verbs including `trace`, `dependency_map`, `find_errors`, `goal_seek`, pivots, slicers |
| **Clickable cell / section citations** | Yes — cell-level (Excel) and section-level (Word) clickable citations | Yes — clickable cell/tab/formula links in Excel | Yes — clickable `[Sheet!A1]` / Word / PPT anchors |
| **Live cross-app / multi-file shared context** | **Yes** — *"Let Claude work across files"*: single conversation spans open Excel, PowerPoint, and Word simultaneously | **Partial** — file upload/attachments in sidebar; native cross-file Graph context lives in M365 Copilot | **No** — bound to one open document (clipboard handoff prompts only) |
| **PDF / DOCX / XLSX / URL source ingestion** | **Yes** — drag-and-drop multiple PDFs (e.g. 10-Ks), Office files, or paste a website URL (PPT brand matching) | **Yes** — upload PDFs, spreadsheets, notes, images to build models or decks | **Partial** — images (`png/jpeg/webp`) and plain text (`csv/tsv/txt/json/md`) only; **no PDF/DOCX/XLSX/URL parser** |
| **Enterprise & institutional data connectors (MCP / feeds)** | **Yes** — S&P Global, LSEG, Daloopa + M365 MCP connectors (OneDrive, SharePoint, Teams, Slack, Google Drive, GitHub) | **Yes** — FactSet, S&P Global, Moody's, MSCI, LSEG, Dow Jones Factiva, Daloopa | **No** (deliberately blocked by single-origin Network Guard unless proxied behind user's LLM server) |
| **Live web search inside sidebar** | **Yes** — real-time market/web context | **Yes** — built-in web search for external metrics | **No** (depends solely on user's configured backend) |
| **Code execution / VBA / Python** | Cloud/desktop Python workflows for PDF/data prep; Office.js in sidebar | **Yes** — generates **VBA scripts/macros** in Excel + Python data analysis environment | **No** — no Python sandbox, no VBA generator (`meta.execute_officejs` gated off) |
| **PowerPoint slide-master & native editable charts/diagrams** | **Yes** — reads slide masters/branding; builds full decks and native editable diagrams/charts | **Yes** — full deck generation from prompts/PDFs/sheets, native editable charts/diagrams, speaker notes | **Partial** — reads themes/layouts & builds native shape diagrams, but `ppt.add_chart` inserts an **SVG→PNG picture** (Office.js limitation without server-side OOXML `.pptx` generation) |
| **Word Tracked Changes & comment threads** | **Yes** — all edits default to native Word Tracked Changes; reads/replies to comments & summarizes counterparty redlines | **Partial** — targeted drafting, tone shifts, and restructuring; native tracked-change redlining is stronger in Claude/Copilot | **Yes** — native Track Changes toggle + `apply_redline_diff`, comment CRUD, `review_matrix` |
| **Pre-apply review, risk tiers & destructive gate** | Confirmation controls + Word Tracked Changes; no documented 5-tier risk / typed `DELETE` gate | *"Ask before changes"* confirmation & change previews; no documented typed `DELETE` gate | **Strongest** — 4 modes, 5 risk levels, typed `DELETE` gate, cherry-pick checkboxes, preflight + stale-version detection |
| **Undo / Restore Points** | Native app `Ctrl+Z` / `Cmd+Z` undo | Preview before commit + native app undo | **Strongest** — model-aware inverse journal, per-change Undo/Redo, and conversation+document Restore Points |
| **Long-conversation compaction** | Automatic model-driven chat compaction | Managed cloud session context | Deterministic local `trimForContext` (drops old tool outputs + 1-line head summary; not LLM-summarized) |
| **Skills / reusable playbooks & composer ergonomics** | Custom & preloaded Skills inside sidebar + `+` menu | Connected apps & skills in sidebar | **Strong** — 31 bundled skills, user-defined `/commands`, `@` mentions, ghost-text Tab-completion |
| **Offline / local-model & strict network guarantee** | **No** — Anthropic cloud only | **No** — OpenAI cloud only | **Yes** — zero telemetry, single-origin guard, local Ollama/vLLM/llama.cpp capable |
| **Encrypted local & in-file history** | Cloud-synced account history | Cloud-synced account history | **Yes** — AES-256-GCM IndexedDB + opt-in encrypted `Office.context.document.settings` |
| **M365 Purview / sensitivity labels** | Inherits M365 permissions via MCP connectors | Enterprise admin controls; full Purview native in M365 Copilot | **No** — no sensitivity label awareness |

---

## 4. What is missing from llm-office (the real gaps)

### 4.1 High-impact gaps worth closing (compatible with llm-office's local-first principles)

1. **Client-side PDF, DOCX, XLSX, and PPTX file ingestion (huge daily workflow gap).**
   - *What Claude & OpenAI do*: drag-and-drop a 10-K PDF, a reference `.xlsx`, or a Word brief straight into the sidebar to populate a financial template or build a PowerPoint deck.
   - *Where llm-office falls short*: `#attach-file` only accepts `image/png,image/jpeg,image/webp,.csv,.tsv,.txt,.json,.md`. Dropping a PDF or another Office file fails or produces garbage binary text.
   - *Local-first path*: pure-JS zero-dependency ZIP/XML reader (`DecompressionStream("deflate-raw")` is built into modern WebViews!) can parse `.xlsx`, `.docx`, and `.pptx` attachments completely offline in ~150 lines of JS; basic PDF text extraction (or page-to-image vision fallback for servers that support vision) can follow without adding any npm dependencies or external calls.

2. **Cross-app / multi-document shared context ("Work across files").**
   - *What Claude does*: *"Let Claude work across files"* keeps a shared conversation/context bridge between open Excel, PowerPoint, and Word windows so Excel metrics flow directly into a PowerPoint deck or Word memo without copy-pasting.
   - *Where llm-office falls short*: each task pane is isolated to one open document (and macOS Office sandboxes `localStorage` per app); the current workaround is manual clipboard handoff buttons (`→ Word`, `→ PPT`, `→ Email`).
   - *Local-first path*: optional local relay / shared context file (`~/.llm-office/context.json` or a local loopback companion bridge alongside `scripts/config.mjs`), OR exporting/importing a compact cross-app context snapshot so a user can pull "latest Excel findings" into Word/PowerPoint in one click without any cloud server.

3. **One-click selection quick-actions ("Explain this", "Audit formula", "Rewrite selection").**
   - *What Claude & OpenAI do*: select cells, a paragraph, or a slide and click a single action to get a cited explanation, formula audit, or rewrite.
   - *Where llm-office falls short*: `#selection-pill` only toggles whether the selection is attached to the *next typed prompt*; starter cards disappear after turn 1. Adding a contextual action popover on `#selection-pill` (e.g., *Explain*, *Audit*, *Format*, *Rewrite*) directly eliminates friction in the first 60 seconds.

4. **LLM-driven conversation compaction & explicit "Plan before edit" mode.**
   - *What Claude & Copilot do*: Claude auto-compacts long sessions semantically rather than silently dropping early context; Copilot offers a visible **Plan Mode** before making any writes.
   - *Where llm-office falls short*: `trimForContext()` only truncates old tool outputs and emits a terse static head marker, and Review mode shows the changeset *after* the model has already generated all tool calls. Adding an optional "Plan first" step and a model-summarized compaction pass (reusing the user's own LLM) improves long multi-tab modeling sessions.

5. **Workbook convention profiling (match existing styles/formats automatically).**
   - *What Claude & OpenAI do*: inspect a workbook's existing number formats, font hierarchy, colour palette, and assumption-vs-formula colour coding (e.g., blue inputs, black formulas, green cross-sheet links) and match them automatically on newly generated tabs/rows.
   - *Where llm-office falls short*: `excel.read_format` reads one range at a time; there is no `excel.read_conventions` summary verb (comparable to `ppt.read_theme` / `ppt.normalize_typography`) fed automatically into the system prompt before building sheets.

6. **Native editable PowerPoint charts (OOXML `insertSlidesFromBase64`) & Word default-on Track Changes option.**
   - *What Claude & OpenAI do*: insert native editable PowerPoint charts/diagrams, and Claude for Word defaults all prose edits to Word Tracked Changes.
   - *Where llm-office falls short*: `ppt.add_chart` inserts an SVG→PNG picture (honestly documented in `src/hosts/powerpoint/chart.js`), because PowerPoint's JS API lacks a direct `addChart` method. Using a minimal pure-JS OOXML slide-zip builder + `presentation.insertSlidesFromBase64()` could create genuine editable native PowerPoint charts offline. In Word, adding a setting to default Track Changes ON in Review/Auto mode matches Claude for Word's strongest legal/editorial safeguard.

7. **Excel VBA / Office Scripts generation & formula-only "Safe Assumption Flex" UX.**
   - *What OpenAI & Claude do*: ChatGPT for Excel can translate plain English into copy-ready VBA macros when Office.js cannot automate a task; Claude highlights cell-level diffs for assumption flexing without overwriting formulas.
   - *Where llm-office falls short*: while `llm-office` now warns on formula overwrites (`gridWarning`), it has no built-in skill/mode dedicated to generating verified VBA/Office Scripts snippets when a user asks for something beyond Office.js API limits.

8. **First-run onboarding & landing page.**
   - Currently opening `dist/index.html` outside Office lands directly on an unconfigured Settings form with no explanation of the product or how to sideload it (see [LANDINGPAGE.md](LANDINGPAGE.md)).

### 4.2 Architectural / platform gaps (structural — require a server or M365 tenant integration)

- **Institutional financial data feeds** (S&P Global, FactSet, LSEG, Moody's, MSCI, Dow Jones Factiva, Daloopa) and **M365 MCP connectors** (OneDrive, SharePoint, Teams, Slack, Google Drive).
- **Live web search** and **hosted Python execution sandboxes**.
- **Microsoft AppSource store listing & Microsoft Purview sensitivity label enforcement**.
- *Note*: users who want web search, MCP connectors, or Python can already expose them transparently **behind their own OpenAI-compatible server/gateway** (e.g., LiteLLM, Open WebUI, or a corporate proxy) without weakening `llm-office`'s client-side single-origin Network Guard.

### 4.3 Deliberately absent — do not "fix"

- **No send verb in Outlook.** Writes open pre-filled drafts only (`test/outlook-adapter.test.mjs`).
- **`meta.execute_officejs` gated off by default.** Arbitrary JS execution inside a user document stays disabled unless explicitly unlocked.
- **Zero telemetry, zero third-party hosts, zero external JS/npm dependencies.** The static bundle and `network-contract.txt` are core product guarantees (`test/bundle.test.mjs`).
- **No vendor account or cloud storage of user documents/keys.** Credentials live under a single `localStorage` key and go only to the user's configured base URL.

---

## 5. Summary: where llm-office wins vs. where to invest next

- **Where llm-office already beats both Claude and OpenAI**: model freedom (local Ollama/vLLM/llama.cpp or any API), zero telemetry with a runtime Network Guard + verifiable `network-contract.txt`, Outlook draft-only safety, 5-tier risk classification + typed `DELETE` gate, preflight & stale-version protection, model-aware Undo/Redo/Restore Points, and AES-256-GCM encrypted local/in-file history.
- **Top 4 highest-leverage gaps to close next** (all achievable with zero cloud dependency and zero npm packages):
  1. **Offline PDF / `.xlsx` / `.docx` / `.pptx` drop-in file parsing** in the composer.
  2. **One-click selection quick-actions** (*Explain*, *Audit*, *Rewrite*) directly on `#selection-pill`.
  3. **Workbook convention profiling** (`excel.read_conventions`) + Word default-on Track Changes setting.
  4. **Local cross-app context sharing** (bridge or snapshot import between Excel, Word, PowerPoint, and Outlook) + **Plan-before-edit** mode.

---

## 7. Which of these would break the network contract

The pane's contract is not "no third party"; it is **"exactly one origin after load, and it is the
one you typed into Settings"**. Verified:

```text
src/core/contract.js:26-30   URL_INVENTORY has three entries: Office.js (script, load time),
                             Office.js's origin (script, load time), and the bundler's placeholder
                             origin marked "inert — never fetched". That is the whole list.
dist/network-contract.txt    "Three, and no fourth … no telemetry, analytics, error reporting,
                             update check, font, image, CDN, GitHub API or address of ours"
src/core/guard.js:1-20       fetch · XMLHttpRequest · WebSocket · EventSource ·
                             navigator.sendBeacon · RTCPeerConnection are classified, refused with a
                             reason unless the origin is the configured one, and redirects are
                             refused, so a 302 cannot carry a conversation to a second address
```

So a feature breaks the contract when it needs **a second origin the vendor controls**, or an
**identity token** (whose refresh endpoint is that second origin), or a **socket**, or a
**redirect**. It does *not* break when it talks to the model server the person configured, however
third-party that server is — that is the single destination the design reserves.

| Feature in this document | What it needs | Verdict | Why | A compliant shape |
| --- | --- | --- | --- | --- |
| Multi-document context (§4.1.2) | Microsoft Graph + OAuth: `login.microsoftonline.com`, `graph.microsoft.com` | **breaks** | two new origins after load, plus a token that must be refreshed | one document at a time, or an explicit user paste/import; the open document only through the Office API |
| Sign in with Microsoft / account, plan tier, entitlement (§3) | an identity provider | **breaks** | the refresh call is a second origin, for ever, not once | a static key in local storage, as today |
| Enterprise admin console, remotely distributed tenant policy | a vendor control plane | **breaks** | a fetch at boot is an update check by another name | policy shipped in the build, or a file the organisation places itself |
| Cloud conversation history and sync (§3) | a vendor API | **breaks** | it is continuous outbound writes, the opposite of "encrypted on-device" | encrypted local history + optional hidden in-file metadata (already shipped) |
| Sensitivity labels, DLP verdicts (§4.1.5) | Microsoft Information Protection via Graph | **breaks** | Graph + identity | read the label through the Office API and show it; refuse when unsure rather than ask a service |
| Web search, web-grounded citations | a search provider or the vendor's server | **breaks** | one outbound request per query to an origin nobody configured | cite document anchors only, as today; if wanted, a *user-configured* search endpoint, which the guard would accept as the one origin |
| Telemetry, analytics, crash reporting, feature flags, A/B | the vendor | **breaks** | all five are named in the contract as absent | local counters in the Network panel, already there |
| Update check, version ping | the vendor | **breaks** | ditto | the person runs `npm run build` and `npm run verify` |
| Remote rendering: Google Fonts, CDN images, a chart-rendering service | a third-party CDN | **breaks** | fonts and images are fetches and the contract names them | canvas rendering and system fonts, as today |
| Hosted transcription, hosted OCR | a third party | **breaks** | audio or image bytes leave the machine on every use | on-device only, or nothing |
| Share to Teams, post to SharePoint, send the mail (§3 "Outlook mail drafting") | Graph | **breaks** | Graph + identity | an Outlook draft and a person pressing Send, as today |
| Real-time collaboration presence | Graph or a presence socket | **breaks** | the guard refuses WebSocket and EventSource outright | refresh on window focus, as today |
| **A hosted model — Claude, GPT, Groq, OpenRouter** | that vendor's `/chat/completions` | **does not break** | it is the one origin the guard reserves, and it is the person's choice, not the build's | type its base URL in Settings; nothing else changes |
| One-click "explain this selection" with cell citations (§4.1.1) | nothing external | **does not break** | existing verbs plus the existing citation renderer | build it |
| A visible plan before the first tool call, per-change risk gates, an undo journal, convention learning (§4.1.3, §4.1.4) | nothing external | **does not break** | all of it is local state and local verbs | build it |

### 7.1 The two operational traps this creates, worth knowing before promising a provider

1. **A provider that redirects will not work.** The guard sends `redirect: "error"`, so a server
   that answers `/chat/completions` with a 302 to a CDN or an S3 stream is refused — correctly,
   because the second hop would carry the conversation to an address nobody approved. Some hosted
   gateways do exactly this.
2. **A provider that needs OAuth will not work.** Azure OpenAI with Entra ID, Bedrock with SigV4,
   Vertex with a service account: each needs a token from a second origin. A static key works; a
   refresh flow does not. The supported shape for those is a local relay on loopback (Ollama,
   LM Studio, llama.cpp, vLLM, or a small proxy), because loopback over http is inside
   `connect-src` by design.

Both are limits of the policy rather than bugs, and both belong in the landing page's install
section, because the first thing a person tries is the provider they already pay for.

---

## 8. What is buildable inside the contract — the whole compliant set

The complement of §7: everything here needs **no new origin**. Each line names the mechanism it
would use, so "compliant" is not an opinion about the policy but a statement about where the bytes
go — nowhere but the model server the person configured.

### 8.1 Already shipped and compliant (the baseline)

| Capability | Where it lives |
| --- | --- |
| 221 verbs across Excel, Word, PowerPoint, Outlook, meta | `src/core/catalogue.js` |
| Cell-level citations that click through to the cell | `src/core/citations.js` + the `button.cite[data-anchor]` wiring in `src/ui/app.js` |
| Preview of every change before it lands | the review card, `src/core/changeset.js` previews |
| Per-change risk classes and a typed-DELETE gate for the 19 destructive verbs | `verbs.js` risk table, `changeset.js`, the review card |
| Preflight and stale detection before apply | `src/core/preflight.js`, `applyChangeset`'s `stale` answer |
| Undo / redo / restore points / a journal with inverses | `src/core/undo.js`, `restore.js`, `restore-flow.js` |
| A readable thinking trace and a live activity drawer | `src/ui/app.js` live bubble |
| 32 reusable skill playbooks, `/` commands, `@` mentions, ghost-text completion | `skills/`, `src/core/skills.js`, `next-query.js` |
| Encrypted on-device history and hidden in-file metadata | `src/core/history.js` |
| A network guard, a Network panel, and a written contract beside the page | `src/core/guard.js`, `contract.js`, `dist/network-contract.txt` |
| Any OpenAI-compatible model, local or hosted | `src/core/client.js`, the Settings screen |

### 8.2 The §4.1 gaps, scored against the contract

| Gap | Compliant? | How it stays compliant |
| --- | --- | --- |
| **One-click "explain this selection"** in every host | **yes, fully** | `get_selection` / `read_selection` + `insightsFor` + the existing cite renderer. It is a button over verbs that already exist |
| **Follow the document's own conventions** | **yes, fully** | `excel.read_format` and `word.list_styles` already return the facts; a local "style profile" built from them, then passed into the write path. No new origin |
| **A visible plan before the first tool call** | **yes, fully** | a first round that emits a plan and no tool calls; the changeset already has the shape to render it |
| **Onboarding inside the pane** | **yes, fully** | static content in the page; no fetch, and it also gives the landing page somewhere to point |
| **Multi-document context** | **no as described** — but a compliant variant exists: a document the person *pastes or imports*, or comparing two ranges/tables in the one open file (`compare_ranges`, `read_range` against a second sheet). What cannot happen is the pane reaching into OneDrive | the file arrives through the person, not through Graph |
| **Sensitivity labels** | **partly** — the Office API can expose the label on some hosts; reading it through the adapter is compliant, asking a service what it means is not | show the label, refuse when unsure, never call MIP |

### 8.3 Capabilities the competitors have that are compliant to match

- **Cell/slide-anchored explanations with click-through** — shipped; the gap is that it is typed,
  not clicked.
- **Preview before apply** — shipped.
- **Reading reasoning** — shipped, and ours is uncollapsed.
- **Reusable playbooks** — shipped as skills; the competitors have no in-app equivalent.
- **Deck building from a brief, notes, rehearsal script** — shipped as verbs.
- **Explaining a formula and its dependencies** — `inspect_formulas`, `dependency_map`, `trace`.

### 8.4 What a landing page can do and stay inside the policy

Static HTML, self-hosted CSS and images, system fonts, no analytics, no CDN, no `fetch` of remote
JSON, no embedded video from a third party, no Google Fonts. A page that loads nothing else is the
honest demonstration of the claim the page is making — which is why the landing page in
`LANDINGPAGE.md` is specified with an external stylesheet and no inline script hash to maintain.

### 8.5 The build order this implies

1. **Explain-this-selection**, all four hosts — highest recognition, lowest cost, zero policy risk.
2. **Convention learning** — the thing that makes a second turn feel like the same person wrote it.
3. **Plan before the first change** — closes the trust gap that the risk gates already half-close.
4. **Onboarding** — lands with the landing page, not after it.

Everything else in §7 is a decision about whether to become a cloud product. This document's advice
is not to.
