# llm-office

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/logo-lockup-dark.svg">
  <img src="assets/logo-lockup.svg" alt="llm-office" width="244" height="80">
</picture>

A Microsoft Office task pane for **Excel, Word and PowerPoint** packaged as one static
HTML file that talks to **any OpenAI-compatible API**: list models with `GET /models`,
stream turns with `POST /chat/completions`, and edit workbooks, documents and decks using
**173 native Office.js verbs** (88 Excel · 50 Word · 35 PowerPoint) + **7 meta-tools**
(**180 tools total**), **14 built-in Office skills**, visual-diff review cards, preflight
staleness checks, timed auto-apply, restore points, and reversible undo/redo. Serve it from
GitHub Pages (or any static HTTPS host) and it connects straight from the user's laptop to
whichever model server they configure — with no server of ours, no proxy, no helper program
and no build step at run time.

```text
  ┌────────────────────────────────────────────────────────────────────────────┐
  │                 USER'S LAPTOP  (Excel · Word · PowerPoint)                 │
  │                                                                            │
  │   ┌────────────────────────────────────────────────────────────────────┐   │
  │   │  llm-office Task Pane  (single-file index.html, sha256-pinned)     │   │
  │   │                                                                    │   │
  │   │  • Settings (localStorage)   • 173 Excel / Word / PowerPoint verbs │   │
  │   │  • Chat + @mentions + Files  • Visual-Diff Review + Typed DELETE   │   │
  │   │  • 14 Built-in Skills        • Undo/Redo + Restore Points + Guard  │   │
  │   └───────────────┬──────────────────────┬─────────────────────┬───────┘   │
  └───────────────────┼──────────────────────┼─────────────────────┼───────────┘
                      │                      │                     │
      1. Static load  │  (GET only;          │ 2. Host runtime     │ 3. Direct API calls
         once on open │   nothing sent back) │    (Office.js)      │    GET /models
                      ▼                      ▼                     │    POST /chat/completions
  ┌──────────────────────────────┐  ┌──────────────────────────┐   │    (your URL, your key,
  │  Static Host (GitHub Pages   │  │  Microsoft Office CDN    │   │     CORS / LAN / local)
  │  or `npm run serve`)         │  │  appsforoffice.          │   ▼
  │                              │  │  microsoft.com           │  ┌───────────────────────────┐
  │  • index.html  (one bundle)  │  └──────────────────────────┘  │  Your Model Server        │
  │  • manifest.xml (3 hosts)    │                                │                           │
  │  • icon-{16..128}.png        │                                │  • Ollama / LM Studio     │
  │  • network-contract.txt      │                                │  • llama.cpp / vLLM       │
  └──────────────────────────────┘                                │  • OpenAI / OpenRouter /  │
                                                                  │    corporate API gateway  │
                                                                  └───────────────────────────┘
```

The key, the username and the password live in that browser's local storage on that
machine. They are never in the repository, never in a URL, never in a log, and never sent
anywhere except the base URL typed into the pane.

## Quick start

```bash
npm test                       # builds the bundle in a temp dir and runs every check
npm run build                  # writes dist/: index.html, manifest.xml, icons, the contract
npm run build -- --pages https://you.github.io/llm-office/
npm run build -- --check       # dist/ must equal what this tree builds
npm run sideload -- install --url https://you.github.io/llm-office/   # put it in Excel, Word, PowerPoint
```

Nothing is installed: no dependencies, no bundler, Node 20 or newer for the build and the
tests only. **The add-in itself needs no Node at run time.**

To publish: push to `main`. `.github/workflows/pages.yml` tests, checks `dist/`, rebuilds
it for your Pages URL and uploads it with `actions/deploy-pages`. In the repository's
Settings → Pages, set the source to "GitHub Actions". The page is then at
`https://<user>.github.io/<repo>/`.

## Sideloading

Office loads a task pane only over **https** from an address it can reach, so publish
first (or serve `dist/` from any https host) and then sideload the manifest that came out
of the build with your Pages URL in it.

There is one manifest, `manifests/manifest.xml`. It declares all three hosts — `Workbook`,
`Document` and `Presentation` — and gives each of them the same ribbon group and button in
`VersionOverrides`, so all three apps get the add-in from one file with one `Id`. It has one
parameter, `__PAGES_URL__`: the folder URL ending in `/` where `index.html` and the five
`icon-*.png` files are served. The build fills it in and writes `dist/manifest.xml`, which is
the only manifest in `dist/`.

Two ways to get that manifest with **your** Pages URL in it:

- download the deployed one — `https://<user>.github.io/<repo>/manifest.xml`, which the
  workflow already built for the right base URL; or
- build one: `npm run build -- --pages https://<user>.github.io/<repo>/` and take
  `dist/manifest.xml`, then `npm run build` again to put `dist/` back to the committed
  placeholder build that `npm run build -- --check` compares against.

### The sideloader

`scripts/sideload.mjs` puts the manifest where each app looks for a sideloaded add-in, so the
upload screens are not needed at all. It is a plain Node command with no dependency beyond
Node: it renders `manifests/manifest.xml` locally, exactly as the build would, so no build has
to have run, and it makes no network request and reads no settings — it never sees a base URL,
a key or a password, so it cannot print or store one.

```bash
npm run sideload -- install --url https://<user>.github.io/<repo>/   # all three apps
npm run sideload -- status                                          # what is installed, and where
npm run sideload -- uninstall                                       # take it away again
```

It is also exposed as the `llm-office-sideload` bin, so the same three commands work as
`npx llm-office-sideload install …` from an installed copy.

| Flag | What it does |
| --- | --- |
| `--url <url>` | The Pages URL: https, ending in `/`. Remembered in `~/.llm-office/sideload.json` after the first install, so later commands need no flags. |
| `--hosts excel,word,powerpoint` | One app, or any subset. The default is all three. |
| `--dry-run` | Prints every directory, file and registry action, and changes nothing. |
| `--home <dir>` | Use another home directory: the state file and the Office folders are both looked for under it. The tests use this, and never touch the real ones. |

What it does on each platform:

- **macOS** — writes the rendered manifest to
  `~/Library/Containers/com.microsoft.{Excel,Word,Powerpoint}/Data/Documents/wef/llm-office.xml`,
  creating `wef` when the app's container exists. A container is created the first time an app
  runs, so an app that is not installed or has never been launched is reported as skipped for
  that app alone, and the others still install.
- **Windows** — writes the rendered manifest to `~/.llm-office/manifest.xml` and registers that
  path under `HKCU\Software\Microsoft\Office\16.0\WEF\Developer`, keyed by the add-in's `Id`,
  with `reg.exe`. One value covers all three apps: Windows has no per-app sideload folder.
- **anything else, and Office on the web** — renders the manifest to
  `~/.llm-office/manifest.xml` and prints the upload steps, because there is no folder or key
  this tool can write.

Then **restart Excel, Word and PowerPoint.** A running app does not look for a new manifest, and
the **llm-office** button will not be in the ribbon until you do.

Uploading by hand still works, and is the route for Office on the web: take `manifest.xml`,
then **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in** (on the web it is
**Automation → Add-ins**), and reload the document.

Install is idempotent — the manifest is written byte for byte, and a file that already holds
those bytes is left alone — and uninstall removes only what this tool installed. Every file it
writes is recorded with its sha256, so a manifest whose bytes have changed since, or one
someone uploaded by hand under another name, is left in place and reported as such.

### Clearing Office's manifest cache

Office keeps its own copy of a sideloaded manifest, and a stale copy keeps pointing the pane at
an old address. Reinstalling, or uploading a manifest with a new `Version`, replaces the cached
copy (`Wef/{…}/Manifests/<Id>_<Version>`). If the ribbon still shows the old address or the old
button, close every Office app and delete the cache:

```bash
# macOS: the wef folder is the cache. Uninstall first if you want this tool's file gone
npm run sideload -- uninstall
rm -rf ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef
rm -rf ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
rm -rf ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef
```

```bat
rem Windows: close the apps first, then
npm run sideload -- uninstall
del /s /q "%LOCALAPPDATA%\Microsoft\Office\16.0\Wef"
```

## Where the pane comes from: GitHub Pages, or your own machine

By default Office fetches the pane from GitHub Pages. `npm run sideload -- install` with no
address uses, in order: the address remembered from the last install, the `LLM_OFFICE_PAGES_URL`
variable, `package.json`'s `homepage`, and the Pages address of this checkout's `origin` remote
(`git@github.com:you/llm-office.git` → `https://you.github.io/llm-office/`), which is where
`.github/workflows/pages.yml` publishes it. That is worked out from local files; nothing is
contacted.

Self-hosting is the option. The same static files, built and served from an address you control:

```bash
npm run serve                                # https://localhost:8443/ from this laptop
npm run sideload -- install --self-hosted    # point Excel, Word and PowerPoint at it
```

- `npm run serve` builds the pane for its own address into `~/.llm-office/site`, makes a
  self-signed certificate for `localhost` in `~/.llm-office/certs` (once, with `openssl`), and
  prints the one command that makes this machine trust it. Office will not load a pane from an
  untrusted certificate, and that command changes your keychain, so it is printed for you to run
  rather than run for you.
- It has to be running while Office is open: Office downloads the page again every time the pane
  opens.
- For a server of your own instead of this laptop, `npm run build -- --pages
  https://office.example.internal/llm/` writes `dist/` for any static host, or `npm run serve --
  --host 0.0.0.0 --public-url https://office.example.internal/llm/ --cert … --key …` serves it
  here; then `npm run sideload -- install --self-hosted --url https://office.example.internal/llm/`.
- To go back: `npm run sideload -- install --url https://you.github.io/llm-office/`.

Your settings live in the browser storage of whichever origin served the page, so a pane loaded
from another origin starts with an empty settings screen.

## Verifying that nothing goes back to where the add-in came from

The claim: once the page has been downloaded, the origin it came from receives nothing from it —
no key, no prompt, no document text, no request at all until the next download. Three checks,
from the cheapest to the one that involves the real Office.

**1. A real browser, automatically — `npm run audit -- --browser`** (also part of `npm test`).
The built pane is loaded in headless Chrome from a local origin that records every request it
receives. The pane is given a random API key and prompt as canaries and chats with a stub model
server on a different origin. Then the page is made to attack its own origin with the key in
hand: `fetch`, a POST, XHR, `sendBeacon`, WebSocket, EventSource, an image, a stylesheet, a
script, a frame and a form post. It passes only if the model server received the key and the
prompt (so they were live), the origin received the page download and nothing else, and every
attack was refused. Every host name except `localhost` is made unresolvable for the run.

**2. The real Office — `npm run serve`.** Self-host the pane and the origin is a process on your
desk that prints every request Excel, Word or PowerPoint sends it:

```bash
printf '%s\n' "$YOUR_API_KEY" "a sentence you will type into the chat" > /tmp/canaries.txt
npm run serve -- --canary-file /tmp/canaries.txt --log origin-requests.jsonl
# in another terminal: npm run sideload -- install --self-hosted, then use the add-in as usual
# Ctrl-C prints the verdict and exits 1 on a violation
```

Each request is `ok` (a GET or HEAD of a served file with no body, cookie or credential),
`review` (an unknown path or query key, shown in full), or `VIOLATION` (any other method, a body,
a `Cookie` or `Authorization` header, or a canary anywhere in the URL, a header or the body —
matched raw, URL-encoded and base64). Canaries are never printed or logged, only numbered. Expect
to see one thing besides the path: Office appends `?_host_Info=…` to the page's address, naming
the app, platform, version and locale. That goes with the download itself and is listed in the
verdict so you can read exactly what it said.

**3. The same bytes on GitHub Pages — `npm run audit -- --url https://you.github.io/llm-office/`.**
You cannot read GitHub's request log, so this proves the other half: that Pages is serving,
byte for byte, what this checkout builds — the code checks 1 and 2 were run on. The page's
policy pins its one script by hash, so no other script can run in it.

What this does and does not establish:

- Inside the page, three things hold the line: the guard refuses every request that is not to
  your model server and counts the ones aimed at the page's own origin (the Network panel shows
  both numbers); the policy allows images, fonts, frames, forms, workers and media from nowhere;
  and only the one hash-pinned script runs.
- A page can always navigate its own window to another address, and no policy a static page can
  carry forbids that. The shipped script never does; check 3 is what tells you the shipped
  script is the one you are being served.
- GitHub Pages is re-downloaded on every pane open, so the guarantee is about the build you
  audited. If the repository changes, what Pages serves changes; rerun check 3, or self-host to
  pin it.
- Every repository under one account shares the origin `https://<user>.github.io`, and browser
  storage is per origin, so another Pages site of the same account opened in the same Office
  webview could read the stored settings. A custom domain for this repository, or self-hosting,
  gives the pane an origin of its own.
- Office itself (the application, not this add-in) talks to Microsoft, and it fetches the
  manifest's icons from the origin. Check 2 shows everything that reaches the origin whoever
  sent it; nothing here measures what Office sends to Microsoft.

## Office engine, capabilities and editing modes

When opened inside **Excel**, **Word**, or **PowerPoint**, `llm-office` detects the active
host from `Office.onReady`, loads that host's native adapter (`Excel.run`, `Word.run`, or
`PowerPoint.run`), and gates every verb against the Office version's supported requirement
sets so the model is only offered tools this installation can actually run.

```text
  ┌───────────────────────┐     ┌─────────────────────────────────────────────┐
  │  Document Snapshot    │────▶│  Model Turn  (OpenAI-compatible API)        │
  │  + Drift Fingerprint  │     │  • 173 host-gated verbs + 14 Office skills  │
  │  + @mentions & Files  │     │  • meta.lookup_api + meta.ask_person        │
  └───────────────────────┘     └──────────────────────┬──────────────────────┘
                                                       │ tool_calls
                                                       ▼
                                ┌─────────────────────────────────────────────┐
                                │  Policy Gate  (read-only / review /         │
                                │                append / timed yolo)         │
                                │  • reads run immediately + injection scan   │
                                │    (<document_content> framing)             │
                                │  • writes check external-write fence        │
                                └────────────┬────────────────────┬───────────┘
                                             │                    │
                               review / ask  │                    │ auto-apply
                                             ▼                    ▼
                                ┌──────────────────────┐  ┌─────────────────────────┐
                                │  Visual-Diff Review  │  │  Preflight + Changeset  │
                                │  • grid & word diffs │─▶│  • staleness check      │
                                │  • grouped by target │  │  • writes before charts │
                                │  • typed DELETE gate │  │  • capture inverse      │
                                └──────────────────────┘  └────────────┬────────────┘
                                                                       │
                                                                       ▼
                                ┌──────────────────────┐  ┌─────────────────────────┐
                                │  Undo / Redo &       │◀─│  Native Office Adapter  │
                                │  Restore Points      │  │  Excel · Word · PPT     │
                                └──────────────────────┘  └─────────────────────────┘
```

| Host | Native verbs | Key capabilities |
| --- | --- | --- |
| **Excel** (`Excel.run`) | **88** | Multi-cell range read/write with live formulas (`=AVERAGE(...)`, `=SUM(...)`), formatting, number formats, accounting borders (`grid`/`box`/`total`), print & PDF page setup, find & replace, duplicate removal, tab colour-coding, internal workbook navigation links, row/column outline grouping, structured tables (create, insert calculated columns, total rows, styles), charts, pivot tables, slicers, conditional formatting, data validation, autofilter, sort, fill-down, named ranges, comments, goal seek, formula evaluation, **one-shot `inspect_formulas` model audit**, **one-shot `summarize_column` statistical profiler**, precedent/dependent tracing, sheet management, range image capture |
| **Word** (`Word.run`) | **50** | Paragraph-window reading & in-place editing preserving styles, direct paragraph/selection formatting, styled headings (`H1`–`H6`), section breaks, search & replace, named style restyling, native footnotes & bookmarks, tables (insert, read, bulk `style_table` zebra banding, cell styling, add/delete rows), bulleted/numbered lists, headers & footers, dynamic fields & TOC, comments & replies, tracked changes (list, accept, reject), flat-OPC OOXML insertion, page setup, images, **one-shot `document_audit`** (heading skips, placeholders, long sentences) |
| **PowerPoint** (`PowerPoint.run`) | **35** | Deck outline snapshots, live slide & shape selection reading, layout & theme reading, add/duplicate/move/hide/delete slides, solid slide backgrounds, apply layouts, text & bullet editing, text boxes, shapes & diagrams, shape fill/outline/transparency styling, **multi-shape `align_shapes` & distribution**, **one-shot KPI `add_callout_card`**, tables & per-cell `format_table_cell`, theme-coloured Canvas 2D PNG charts, speaker notes, find & replace across slides, slide image capture, **one-shot `deck_audit`** (untitled slides, dense text, overlaps, placeholders) |
| **Meta-tools & Skills** | **7 + 14 skills** | `meta.skills_list`, `meta.skills_suggest`, `meta.skills_load` (**14 bundled playbooks** covering financial model audits, executive dashboards, data profiling, sensitivity tables, scenarios, data cleanup, formula debugging, Word academic polish / plain-English / redline summaries, PowerPoint outlines / visual polish / speaker notes), `meta.lookup_api` (offline Office.js index), `meta.ask_person`, `meta.changeset_preview` |

**Editing modes & safety stack** (controlled in the Chat toolbar when editing is enabled in Settings):

- **Read-only** — reads, snapshots, audits, error tracing and clickable citations run; all edits are refused.
- **Review changes** — every write queues into a **Visual-Diff Review Card** (grid cell diffs, inline word diffs, grouped by target when >5 changes) with a **Preflight staleness check** before applying.
- **Append** — new additive content applies immediately; overwrites and deletions ask first.
- **Auto-apply (timed yolo)** — additive, overwrite and structural edits apply immediately with a **30-minute inactivity countdown** (auto-reverts to Review on expiry or external edits in Office); destructive deletions still require typing **`DELETE`** to confirm.
- **Undo / Redo & Restore Points** — reversible edits are journaled for one-click **Undo**, **Undo all**, **Redo**, and full **Restore turn** checkpoints that rewind both the document and conversation together.
- **`@mentions`, Insights & Local Attachments** — type `@` to target exact sheets, tables, named ranges, headings, or slides; click proactive error/comment/slide insights on open; attach PNG/JPEG images or CSV/text files locally without any upload server.

## The settings screen

The pane opens on Settings the first time, and nothing can be sent until it is filled in.

| Field | What it is |
| --- | --- |
| Base URL | The full base URL, up to but not including `/chat/completions`: scheme, host, port and path. `/v1` on the end for most OpenAI-compatible servers. A base URL pasted with `/chat/completions` on the end is accepted and trimmed. |
| Model | Typed, or picked from the server's `GET {base}/models` with **List models**. No model is guessed and none is switched silently. |
| Authentication | One of: bearer token (`Authorization: Bearer …`), username and password (HTTP basic), a custom header (name and value, e.g. `api-key`), or nothing for a server with auth switched off. |
| Tools | Whether the model may read the current selection. A second switch allows writing into the document, and is off by default. |

Settings are saved to `localStorage` under one key (`llm-office.settings.v1`) when you
press **Save**, and **Clear all settings** removes that key — base URL, model and every
credential with it. Local storage is plain text in your browser profile, not a keychain:
anybody who can run code in that profile, or read its files, can read it.

The **Network** panel lists the origin the guard allows, every request made this session,
and every request refused, from the guard's own memory.

## Pointing it at a model server

The pane needs the server to answer two routes: `GET {base}/models` and
`POST {base}/chat/completions`. Anything that speaks the OpenAI API does.

### On your own machine

| Server | Base URL | Notes |
| --- | --- | --- |
| Ollama | `http://localhost:11434/v1` | CORS is closed to other origins by default: start it with `OLLAMA_ORIGINS=https://you.github.io ollama serve` (on macOS, `launchctl setenv OLLAMA_ORIGINS …` before the app starts; on Windows, set the variable in the environment and restart Ollama). No key needed. |
| LM Studio | `http://localhost:1234/v1` | Turn on **Enable CORS** in the server settings (Developer → Server), or start it with `lms server start --cors`. No key unless you set one. |
| llama.cpp | `http://localhost:8080/v1` | `llama-server -m model.gguf --port 8080`. It binds to 127.0.0.1, has no API key by default and reflects any `Origin` back, so it works from this page as it stands. Add `--api-key …` and put that in the pane's bearer field before you bind it anywhere else. |
| vLLM | `http://localhost:8000/v1` | `vllm serve <model> --api-key <token>`. Recent releases close CORS by default, so pass your page's origin too: `--allowed-origins '["https://you.github.io"]'`. |

Whether a given build of a server sends `Access-Control-Allow-Origin` for your page is a
fact about that build, not about this add-in. Check it in one command before blaming the
pane:

```bash
curl -i -H "Origin: https://you.github.io" http://localhost:11434/v1/models
```

The response must contain `access-control-allow-origin` naming your page (or `*`), and for
a preflight, `access-control-allow-headers` must cover `authorization` and
`content-type` — the only two headers the pane sends, plus your custom auth header if you
chose one.

### Hosted

Any of these work as a base URL plus a bearer key in the pane, if the provider allows
browser requests from your page's origin:

- OpenAI-compatible endpoints: `https://api.openai.com/v1`, `https://api.together.xyz/v1`,
  `https://api.groq.com/openai/v1`, `https://openrouter.ai/api/v1`, `https://api.mistral.ai/v1`,
  `https://api.deepseek.com/v1`.
- A gateway or proxy in front of any of them: point the base URL at the proxy and use the
  proxy's key. **This is the recommended shape for a team**, because it is the one place
  where CORS, keys and models can be managed centrally.
- Azure OpenAI: the base URL includes the deployment, e.g.
  `https://<resource>.openai.azure.com/openai/deployments/<deployment>` — the pane appends
  `/chat/completions`, and Azure needs its `api-version` query parameter, which this pane
  does not add. Put a small proxy in front of Azure, or use its `/v1` compatible route if
  your resource has one.

## The real-world limits

**CORS is the server's decision, and the browser enforces it.** A page on
`https://you.github.io` is a different origin from `http://localhost:11434`, so the server
must name your page in `Access-Control-Allow-Origin` and must answer the preflight for
`POST` with `authorization` and `content-type`. Nothing an add-in can do gets around that.
When it is missing, the pane sees a network error and cannot tell it from a refused key or
a server that is down — so it says all three.

**Mixed content.** Office on the web and Office on Windows render the pane in a Chromium
webview, which treats `http://localhost` and `http://127.0.0.1` as secure and lets an https
page reach them. Any other plain-http address — `http://192.168.1.9:8080`, a LAN name, a
`http://` tunnel — is blocked as mixed content before a request is made, and no CSP entry
can change that. The rule in practice:

- page over https → `http://localhost` or `http://127.0.0.1`: allowed;
- page over https → any other `http://`: **blocked**; use https on the server (a
  self-signed certificate the machine trusts, or a tunnel with TLS), or move the server to
  the loopback address;
- page over https → `https://`: fine, subject to CORS and the server's certificate.

The WebKit webview (Office on macOS) is stricter about loopback over http. If a local
http server is unreachable on a Mac and reachable on Windows, that is the reason, and the
answer is TLS in front of the server.

**What GitHub can and cannot see.** GitHub Pages is a static file host: it serves
`index.html`, the icons and the manifest, and it sees what any web server sees about that
request — the file asked for, the headers a browser sends, the IP address it came from, and
when. It cannot see anything after the page has loaded: the base URL, the model, the
credential, the prompts, the answers, or which document was open. None of that passes
through GitHub, because the page talks to your model server directly. Two consequences
worth saying out loud:

- This is not private hosting. The page is public, and anyone can read it or host a copy.
  Treat the *page* as public and the *conversation* as going to your model server.
- Whoever can change the deployed file can change what it does and where it sends things.
  The policy in the file pins the script to a hash, `npm run build -- --check` proves the
  file is the one this repository builds, and the Network panel shows what it actually
  contacted this session — but the trust anchor is the repository and the person who can
  push to it.

Do not use GitHub Pages for anything your organisation would call a regulated or
confidential service. It is a static host for a public page, and its terms say as much.

## Network destinations and what is unverified

### Every destination the shipped bundle can contact

Three, and no fourth. This table, `dist/network-contract.txt` and the pane's **Network**
panel say the same thing, and `npm test` fails if the built page grows an address that this
section does not name.

| Destination | What it is | When it is contacted |
| --- | --- | --- |
| Your own Pages origin — `https://<user>.github.io/<repo>/` | `index.html` (the whole pane), `icon-16.png`, `icon-32.png`, `icon-80.png`, and the manifest beside them | The manifest when Office registers the add-in and when it refreshes its list; the page and its icons every time the pane is opened; the page directly if someone loads the URL in a browser |
| `https://appsforoffice.microsoft.com` | Microsoft's Office.js — the host runtime, plus the few files it fetches from its own origin while it initialises (`/lib/1.1/hosted/o15apptofilemappingtable.js` was one in a real run) | Every time the pane opens, before any code in this repository runs. Office will not run an add-in without its runtime, so this one cannot be avoided |
| The base URL from Settings — one origin, exactly as typed | `GET {base}/models`, and `POST {base}/chat/completions` | Only when you press **List models** or send a turn. Nothing is sent while the pane is idle, and nothing at all is sent before **Save** |

There is no fourth. No telemetry, no analytics, no error reporting, no update check, no
fonts or images from a CDN, no GitHub API call, no service worker, no cookie, and no
address of ours: this project has no server to call. Office's own traffic — activation,
licences, the document in SharePoint — is Office talking to Microsoft, and it happens
whether an add-in is installed or not.

### The absolute addresses in the built page

A destination is reached through one of these. The rest are names and one is inert:

| Address | Why it is in the file |
| --- | --- |
| `https://appsforoffice.microsoft.com` | the `script-src` origin Office.js is loaded from |
| `https://appsforoffice.microsoft.com/lib/1.1/hosted/office.js` | the one external `<script src>` in the page |
| `https://bundle.invalid` | the placeholder origin the bundled modules are named under. **Inert**: keys in an in-memory registry, and no request is ever made for them |
| `http://localhost:*`, `http://127.0.0.1:*` | the two plain-http sources in the policy's `connect-src`. Names of permitted sources, not requests |
| `http://schemas.openxmlformats.org/...`, `http://schemas.microsoft.com/office/2006/xmlPackage` | seven standard ECMA-376 / Microsoft OOXML XML namespace URIs required verbatim by Word's `insertOoxml` flat-OPC wrapper. XML identifiers only — never fetched, and omitted from `network-contract.txt` |
| your Pages URL | the pane's own origin, written into the page as `__LLM_OFFICE_PAGES__` so the pane can show where it was served from |

The manifest contains one address of its own: `__PAGES_URL__`, which the build replaces. The
one other address in it is Microsoft's `https://appsforoffice.microsoft.com/lib/1.1/hosted/
office.js`, named in a comment: Office.js is loaded by the page, not by a manifest.

`dist/network-contract.txt` is build output — `npm run build` regenerates it from
`src/core/contract.js`, the same text the pane's Network panel shows. It names the three
destinations above as addresses, and it accounts for the other two strings in words: where the
page itself was served from, and what the policy's `connect-src` permits. Neither is a place the
page can send a request, and a contract that printed them as addresses would name destinations
the bundle has no route to. `test/bundle.test.mjs` fails if that file grows an address the
bundle cannot contact or drops one it can, and if this section stops naming an address the page
contains.

### What could not be verified without a real Office host

Checked here: the built file byte for byte, the settings and client code in Node, the guard
against a stub server on `127.0.0.1`, and the built page loaded in a plain Chromium browser
outside Office — where it renders under its own policy, settings survive a reload, a
streamed turn reaches a local stub with the configured header, and the guard refuses another
origin's fetch, its WebSocket and its beacon. That run is what caught the guard calling the
native `fetch` without its window (`Illegal invocation`); there is now a test for it.

None of the following has been run in Excel, Word or PowerPoint, on the desktop or on the
web, so none of it is claimed:

| Not verified | Why it matters |
| --- | --- |
| That the manifest is accepted by a host, that the ribbon button opens the pane, and that `Office.onReady` settles as expected | the build checks structure, Ids, hosts and the absence of a host-specific requirement set — not Office's own validation |
| `getSelectedDataAsync` and `setSelectedDataAsync` in all three hosts | the code uses only the common API, which is the documented common subset, and "documented" is not "observed" |
| **Mixed content, loopback**: an https page reaching `http://localhost` or `http://127.0.0.1` | expected to be *allowed* — both are potentially trustworthy — and this is the shape most people will use. Also unverified in the WebKit webview on macOS, which is stricter about plain-http loopback than Chromium, so a server that works on Windows may not work on a Mac |
| **Mixed content, LAN**: an https page reaching `http://192.168.1.9:8080`, `http://gpu-box.local:8000` or any other non-loopback plain http address | expected to be *blocked* before a request exists, by the webview and not by this code; the settings screen only warns, and the pane then reports it as "could not be reached", which is what a browser cannot distinguish from CORS or a refused key |
| `localStorage` inside Office webviews: persistence and partitioning | Office on the web runs the pane in an iframe on `*.officeapps.live.com` / `*.sharepoint.com`, where a browser may partition or block storage by top-level site; WebView2 keeps its own profile; clearing the Office cache may take the settings with it. A cleared or blocked store means an empty settings screen, or a Save that reports the settings are kept for this session only |
| That one manifest with three `Hosts` and three `VersionOverrides` blocks is accepted by every one of the three hosts, and that the ribbon button appears in each | the tests check the structure Office documents — three hosts, one group and one control per host with distinct ids, no single host's requirement set — but Office's own validation and rendering only run in Office. `npm run sideload -- status` proves the file is where the app looks, not that the app took it |
| What the sideloader's `reg.exe` call does on a real Windows machine, and whether the app reads `HKCU\Software\Microsoft\Office\16.0\WEF\Developer\<Id>` as the manifest path | the command is printed by `--dry-run` and never executed by the tests, which would otherwise write to a real user's registry. Its key and value name follow the documented sideload-location behaviour, and that is as far as this repository can check it |
| That a manifest update, a new pane URL or a changed origin behaves as expected on a host that has cached an older version | Office caches a sideloaded manifest under `Wef/{…}/Manifests/<Id>_<Version>`; a stale copy would point the pane at an old address. The README says how to clear that cache |
| Whether Office's own network monitor shows any request from Office.js that this page's policy would then block | the policy names Microsoft's origin rather than each file, so it should not — but it has not been watched in a real webview |
| Whether the guard's patches survive an Office webview's hardening | the patches replace `fetch`, `XMLHttpRequest.open`, `WebSocket`, `EventSource`, `sendBeacon` and `RTCPeerConnection`; they are proven in Chromium and in Node, not in WebView2 or WKWebView, where a sealed global would leave only the policy |
| Anything about the server end: CORS headers, a certificate the machine trusts, a proxy in front of a hosted API | those are facts about your server; check with `curl -i -H "Origin: https://<user>.github.io" {base}/models` |

## What enforces it

After it has loaded, the page contacts the base URL in the settings and nothing else. Three
layers hold that line:

```text
  ┌─────────────────────────────────────────────────────────────────────────┐
  │  Layer 1 · Content-Security-Policy  (<meta> first in <head>)            │
  │    • default-src 'none'  • script-src 'sha256-…' appsforoffice.ms       │
  │    • img-src data:       • frame-src / worker-src / form-action 'none'  │
  ├─────────────────────────────────────────────────────────────────────────┤
  │  Layer 2 · Runtime Network Guard  (src/core/guard.js, installed first)  │
  │    • fetch (redirect: "error") pinned to the ONE configured origin      │
  │    • XHR, WebSocket, EventSource, sendBeacon, RTCPeerConnection blocked │
  ├─────────────────────────────────────────────────────────────────────────┤
  │  Layer 3 · Document & Audit Defences                                    │
  │    • External-write fence blocks URL/exfil payloads in formulas & OOXML │
  │    • <document_content> framing + prompt-injection scanner on reads     │
  │    • `npm run audit` verifies live Pages bytes & headless browser run   │
  └─────────────────────────────────────────────────────────────────────────┘
```

1. **A Content-Security-Policy** in the page's own `<head>`, before anything else that
   could make a request: `default-src 'none'`, one inline script allowed **by the sha256 of
   its bytes**, Microsoft's Office.js by origin, `img-src data:`, `font-src data:`, no
   frames, workers, objects, forms, media or manifests.
2. **A runtime guard** in `src/core/guard.js`, which patches `fetch`, `XMLHttpRequest`,
   `WebSocket`, `EventSource`, `navigator.sendBeacon` and `RTCPeerConnection` before any
   other code runs. Every request is compared against the configured origin, refused with a
   reason if it does not match, and a redirect from the matching origin is refused too
   (`redirect: "error"`), so a 302 cannot move the conversation somewhere else.
3. **The client**, which refuses to build a URL for an origin the guard has not approved.

One limit, stated plainly: **a static page cannot name a runtime-chosen origin in its
policy.** `connect-src` is fixed when the file is built. So the default build allows
`https:` origins plus loopback over plain http — `localhost` and `127.0.0.1`, which is also
the pair the settings screen promises; any other plain http address, an IPv6 literal
included, is warned about rather than accepted — and the guard is what narrows all of that
to one origin. If you know the model server in advance — a company proxy, a self-hosted
vLLM — build the page pinned to it and the policy says so exactly:

```bash
npm run build -- --pages https://you.github.io/llm-office/ --connect-origin https://llm.corp.example
```

## The logo

The mark is a document that is also a speech bubble: a white sheet with its top-right corner
folded over and a tail at the bottom left, on a rounded tile that runs from indigo through violet
to fuchsia. On the sheet, three dots — a model typing — in emerald, blue and amber: a
spreadsheet, a document and slides, said by colour alone. No letters, no outlines, flat shapes.

The geometry lives once, as numbers, in `scripts/icons.mjs`. Everything else is drawn from it:

```bash
npm run logo       # writes assets/logo*.svg and src/ui/logo.js
npm run build      # rasterises icon-16/32/64/80/128.png into dist/ (no dependency, same bytes every time)
npm run preview    # writes docs/logo-preview.png with a Chromium-family browser — look at it
```

| File | What it is |
| --- | --- |
| `assets/logo.svg` | The mark at 96 units. Used for 64, 80 and 128 px. |
| `assets/logo-small.svg` | The mark at 16 units, for 16 and 32 px: every edge on a pixel boundary, each dot a two-by-two block at 16 px. |
| `assets/logo-lockup.svg` | The mark and the wordmark, for light backgrounds. |
| `assets/logo-lockup-dark.svg` | The same for dark backgrounds, wordmark in near-white. |
| `src/ui/logo.js` | The small mark as inline SVG for the pane's header, so the page fetches nothing to draw it. |
| `docs/logo-preview.png` | The shipped PNG at every size on white and on dark, plus both lockups. |

| Role | Colour |
| --- | --- |
| Tile, top left | `#4F46E5` indigo |
| Tile, middle | `#7C3AED` violet |
| Tile, bottom right | `#C026D3` fuchsia |
| Sheet | `#FFFFFF` |
| Fold | `#C4B5FD` pale violet |
| Dot 1 — the spreadsheet | `#10B981` emerald |
| Dot 2 — the document | `#3B82F6` blue |
| Dot 3 — the slides | `#F59E0B` amber |
| Sheet shadow | `#1E1B4B` at 26% |
| Wordmark on light / on dark | `#0F172A` / `#F1F5F9` |

Where each copy of the mark comes from, so none of them can drift:

- **the icons** — `npm run build` draws `icon-16/32/64/80/128.png` from the numbers in
  `scripts/icons.mjs`, supersampled, zlib-deflated, byte for byte the same on every machine.
  16 and 32 px get the small drawing; 64 and above get the full one. The PNGs in `dist/`
  are build output and are never edited by hand: `npm run build -- --check` proves it.
- **the manifest** — `manifests/manifest.xml` names `icon-32.png` as the add-in's icon,
  `icon-128.png` as the high-resolution icon and 16/32/80 for the ribbon, all through the one
  `__PAGES_URL__` placeholder, so a sideloaded copy and the Pages copy cannot disagree.
- **the page** — the favicon is the same 16 and 32 px PNGs inlined as `data:` URLs, and the
  header mark is the small drawing as inline SVG from `src/ui/logo.js`. Neither adds a network
  destination: the policy's `img-src data:` already permits the one, and an inline `<svg>` in
  HTML needs no address at all — which is why `src/ui/logo.js` carries no `xmlns`.
- **the README** — the lockup at the top, with `<picture>` choosing the dark version under
  `prefers-color-scheme: dark`.

`npm run preview` re-renders `docs/logo-preview.png`. It needs a Chromium-family browser (Chrome,
Chromium, Brave or Edge, or `CHROME=/path/to/chrome`); the build and the tests need nothing but
Node, so the contact sheet is the only thing here that wants a browser.

The mark cannot reach three places, and none of them is ours: the ribbon button's *label* and the
pane's window chrome are drawn by Office in Office's own type, GitHub's social preview image for
the repository is uploaded in Settings rather than committed, and an SVG whose wordmark uses the
system font stack renders in whatever UI font the viewer's machine has — which is the point of the
stack, but it does mean the lockup's letterforms are not identical everywhere.

## Tests

```bash
npm test        # every test
npm run coverage   # the same tests, with the coverage gate: 100% of lines, branches and functions
```

No dependencies, no mocks of the network layer: the tests run a real OpenAI-compatible stub
server on `127.0.0.1` and speak to it over HTTP.

`npm run coverage` is the gate, not a report to read: it runs `node --test` under
`--experimental-test-coverage` with `--test-coverage-include-all`, so a source file that no test
loads is counted as 0%, and it fails unless `src/` and `scripts/` are at 100% lines, 100% branches
and 100% functions. Every arm of every `?:`, `&&`, `||`, `??` and `if` in the shipped code is
therefore exercised by a test — and where a branch cannot be reached from outside, the code says
why instead of keeping a fallback nobody can prove.

`support/` is not in the gate because it is not shipped: it is the test scaffolding — a small
strict DOM (`support/fake-dom.mjs`), the Office host APIs as a double
(`support/fake-office.mjs`), and the stub and recording servers (`support/stub-server.mjs`).
Testing the fakes would prove nothing about the pane.

| File | What it proves |
| --- | --- |
| `test/settings.test.mjs` | Settings survive a reload through storage alone, one key, clear removes everything, auth headers for bearer/basic/custom, validation and warnings, no credential in a base URL, plain http promised only for the two hosts the policy allows, and a browser that refuses storage gets "kept for this session" rather than a failing Save. |
| `test/client.test.mjs` | `GET {base}/models` and `POST {base}/chat/completions` reach the configured base URL with the configured header, streamed SSE is read, a 401 is an AUTH error, a 5xx is retried, a refused origin receives nothing. |
| `test/guard.test.mjs` | A request to any origin but the configured one is refused before it exists — fetch, XHR, WebSocket, EventSource, WebRTC, beacon, redirect, relative URL, and after the base URL is edited. One test makes the original fetch throw unless it is called with the window as its receiver, which is what a real browser does and Node does not. |
| `test/tools.test.mjs` | Tool calls are assembled from deltas, run against a fake document, returned as `role: "tool"` messages, and writes are gated behind settings. |
| `test/office-engine.test.mjs` | Full multi-host engine: all 75 Excel, 41 Word, 27 PowerPoint and 7 meta verbs registered; requirement-set gating; all four policy modes; changeset write-before-chart ordering; prompt-injection scanning; reversible undo/redo journal; clickable `office:` citations; bundled skills and offline Office.js API index; A1 helpers, Word OOXML packaging, PowerPoint chart specs, and multi-round `runAgent`. |
| `test/sse.test.mjs` | Frames split across reads, keep-alives, `[DONE]`, a buffered answer, an error frame, malformed JSON. |
| `test/bundle.test.mjs` | `dist/` equals a fresh build; the repository and `dist/` hold exactly one manifest, `manifest.xml`, which is well-formed XML, declares `Workbook`, `Document` and `Presentation`, gives each of them a ribbon button with ids that do not collide, names no one host's requirement set, and carries one Pages URL plus Microsoft's Office.js; the page is one static file with one external script; the policy is first and is what this tree computes; every address in the page is either inventoried or accounted for, `network-contract.txt` names the destinations and no other address, and the README section above names every one of them; no vendor names, no baked endpoint or key; no server runtime; local storage written in one place. |
| `test/origin-audit.test.mjs` | Nothing goes back to the origin: the ledger judges plain downloads, review cases and every violation (method, body, cookie, credential, a canary raw, URL-encoded or base64) without repeating a secret; the self-hosting server serves the build untouched, sets no cookie and records a planted leak; a served build is compared with a local one (identical, tampered, missing, favicon-only difference); headless Chrome runs the real bundle with canary key and prompt against a recording origin and every attack on its own origin is refused (skipped where no Chromium-family browser exists); the guard counts refusals aimed at the page's origin; and the sideloader's source is `--url`, then `--self-hosted`, then the remembered address, then GitHub Pages. |
| `test/logo.test.mjs` | The four SVGs are self-contained (well-formed, one namespace, no script, no raster, no font, no address, every internal reference defined); the lockups are semibold-then-regular on a system font stack; `dist/` carries 16/32/64/80/128 px PNGs that are valid and *drawn* (transparent corners, a white sheet, indigo-to-fuchsia across the diagonal, the three dots each in its own colour, more than twenty distinct colours); the manifest names all five through the one placeholder, with the 16/32/80 ribbon images on the group and the button in all three hosts; the page carries the mark as a `data:` favicon and as an inline header SVG, with the same policy hash as ever; `docs/logo-preview.png` exists and has a light and a dark panel; and every generated file (`assets/logo*.svg`, `src/ui/logo.js`) is exactly what `scripts/icons.mjs` writes today, so the vector and the pixels stay one drawing. |
| `test/office-host.test.mjs` | The document side against fakes of both hosts: what Excel and Word are asked for and what comes back — ranges, formulas, number formats, borders, table names, the mode passed to `clear()`, sheet add/activate/rename/delete, a Word table at the selection or the ends of the document, and every refusal (a host that says no, throws, never answers, or is not there). |
| `test/app-pane.test.mjs` | The pane itself, in a real DOM: five scenarios, each its own process, because `app.js` reads storage and patches the window when it is imported. A first run with no Office (the settings screen, listing models, a refused save, clearing, the network panel); a configured pane in Excel (thinking, two tool calls and their chips, a refused key, a server fault, a stop, a tab switch mid-stream, a dead server, the tools turned off); Office present with `onReady` throwing, answering twice, or never answering; and a send stopped by the settings check. |
| `test/serve.test.mjs` | The origin audit and the server that feeds it: what is a plain download, a review or a violation, every spelling of a canary, the ledger's verdict, the server's headers and its 404/405, the self-signed certificate, and the command's own flags — each run against a loopback socket and a throwaway home. |
| `test/audit.test.mjs` | The audit's two halves: the command line with each check injected, the protocol half run against a scripted DevTools client instead of Chrome, a browser that will not start, and a run that cleans up after itself. |
| `test/contract.test.mjs` | The policy as a line of text — the hash check, a pinned `connect-src`, the two leak-plugging statements — and the contract: every inventoried address with a reason, every paragraph still there, the text file and the page's comment. |
| `test/manifest.test.mjs` | The manifest renderer's refusals: no address, a stray placeholder, no `<Id>`; and where an address comes from when nobody says — the variable, `package.json`, the git remote, in that order. |
| `test/build-cli.test.mjs` | The build as a command: `--check` against a committed folder that is missing a file, has changed one, or holds one this tree would not build; the transform for a list export and an aliased import; and the summary the command prints. |
| `test/logo-scripts.test.mjs` | `npm run logo` and `npm run preview` in a throwaway tree: stale, fresh, a check that writes nothing, a browser that fails, one that writes nothing, and no browser at all. |
| `test/sideload.test.mjs` | The sideloader, run against throwaway home directories: install writes the rendered manifest into all three `wef` folders and `status` sees all three; the URL is remembered; install twice changes nothing; uninstall removes only what it wrote and leaves another file in the same folder alone, and leaves a manifest whose bytes have changed; `--dry-run` prints every action and creates nothing; a missing app container is reported for that app without failing the others; the Windows path is printed as the `reg.exe` command a dry run would run; a platform with no folder prints the upload steps; the sources import nothing that can open a socket; the state file holds a URL and paths and no credential. |

## Layout

```
src/core/settings.js       settings, validation, auth headers — the only file that touches local storage
src/core/guard.js          the runtime network guard (fetch/XHR/WebSocket/beacon/redirect)
src/core/client.js         GET /models, POST /chat/completions, retries, error codes
src/core/sse.js            SSE frames → events
src/core/agent.js          streaming multi-round agent loop (retries, continuations, vision, context trimming)
src/core/verbs.js          action catalogue registry and meta-tools
src/core/catalogue.js      combined Excel + Word + PowerPoint verb catalogue
src/core/policy.js         four editing modes (read-only / review / append / yolo) and risk decisions
src/core/changeset.js      ordered changeset queue, approval, execution, and injection scanning
src/core/undo.js           reversible per-change undo and redo journal
src/core/prompt.js         host-aware system prompt builder with <document_content> framing
src/core/citations.js      Markdown renderer and clickable [Sheet1!B12] / [¶14] / [slide 3] citations
src/core/a1.js             A1 cell/range notation, formula detection, and reference helpers
src/core/external.js       external-write fence (blocks URLs/exfil in formulas and OOXML)
src/core/injection.js      prompt-injection scanner for untrusted document reads
src/core/snapshot.js       token-budgeted workbook, document and slide deck snapshots
src/core/skillTools.js     meta.skills_list, meta.skills_suggest, meta.skills_load
src/core/apiIndex.js       offline Office.js API search (meta.lookup_api)
src/core/diff.js           cell-level grid diffs and word-level text diffs for Review Cards
src/core/present.js        individual / grouped / bulk Review Card batch presentation
src/core/preflight.js      live staleness check before applying queued Review Cards
src/core/restore.js        conversation + document restore-point planning
src/core/restore-flow.js   restore-point execution against the host adapter
src/core/yolo.js           30-minute timed auto-apply countdown and expiry rules
src/core/document-state.js external-edit drift fingerprinting and interruption notes
src/core/context-hints.js  @mention target resolution and proactive document insights
src/core/csp.js            the Content-Security-Policy and the Office.js address
src/core/contract.js       the network contract: the panel's text, the page's comment, the inventory
src/hosts/registry.js      host detection (Excel / Word / PowerPoint) and requirement-set verb gating
src/hosts/excel/           88 Excel.run verbs, adapter, charts/pivots/rules/audits, and reversible inverses
src/hosts/word/            50 Word.run verbs, adapter, tracked changes, styles, footnotes, tables, and OOXML wrapper
src/hosts/powerpoint/      35 PowerPoint.run verbs, adapter, KPI cards, alignment, audit, and Canvas 2D PNG charts
src/ui/app.js              the pane: chat, mode selector, visual-diff review cards, undo/redo/restore, @mentions, attachments
src/ui/taskpane.html       the page template the build fills in
src/ui/app.css             the stylesheet, inlined into the build
src/ui/logo.js             the mark in the pane's header, as inline SVG (written by npm run logo)
skills/                    14 bundled SKILL.md Office playbooks (inlined at build time)
references/officejs.json   curated offline Office.js API reference index (inlined at build time)
assets/logo*.svg           the mark and light/dark lockups
manifests/manifest.xml     the one manifest: three hosts, one ribbon button each, __PAGES_URL__ as its one parameter
scripts/build.mjs          the bundle: one HTML file, the manifest, the icons, the contract
scripts/manifest.mjs       the manifest renderer, shared by the build and the sideloader
scripts/serve.mjs          self-hosting: the pane over https from this machine, and the origin audit ledger
scripts/audit.mjs          the browser audit and the served-build comparison
scripts/logo.mjs           writes the logo's vector files from scripts/icons.mjs
scripts/sideload.mjs       install, status and uninstall the manifest for Excel, Word and PowerPoint
scripts/icons.mjs          the mark as pixels: the numbers the SVG is drawn from, and the PNG encoder
scripts/preview.mjs        docs/logo-preview.png: the contact sheet, rendered by a browser
support/stub-server.mjs    the OpenAI-compatible stub the tests talk to
docs/logo-preview.png      every icon size on white and dark, plus both lockups
dist/                      the built bundle — what GitHub Pages serves
```

## Where the code came from

This is a vendor-neutral, zero-server Office task-pane add-in built around a single-file
static bundle (one inline script pinned by its sha256 CSP hash, one unified manifest for
Excel, Word and PowerPoint, and icons beside the page). It pairs a runtime-configurable
OpenAI-compatible client (bearer, basic auth, or custom header, with the runtime network
guard pinning traffic to your one configured origin) with the full multi-host Office engine
— all 143 native Excel, Word and PowerPoint verbs, risk-tiered changeset review, reversible
undo, token-budgeted snapshots, clickable citations, prompt-injection scanning, external-write
fencing, offline Office.js API lookup, and 10 bundled Office skills — with no organisation
branding, no hard-coded gateway, no backend server, and no external build or runtime
dependencies.

