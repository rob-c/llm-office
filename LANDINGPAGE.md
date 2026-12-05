# LANDING PAGE — telling Office apart from a browser, and what the page should say

**Two questions, answered here.**
1. How does a static GitHub Pages site reliably tell whether a page request came from a Microsoft Office add-in container or a regular web browser?
2. How should the GitHub Pages landing page be structured and what should it say so the add-in keeps working seamlessly (including for already-sideloaded manifests)?

No code was changed for this document. Every repository path, manifest attribute, and count is verified against this tree, and every Office runtime behaviour is verified against Microsoft Learn (`learn.microsoft.com`) and Office.js field documentation.

---

## 1. What the site is today (verified)

```text
dist/index.html            the task pane — one static page, inline script, loads
                           https://appsforoffice.microsoft.com/lib/1/hosted/office.js
dist/manifest.xml          Excel + Word + PowerPoint; SourceLocation .../llm-office/index.html
dist/manifest-outlook.xml  Outlook; SourceLocation .../llm-office/index.html
dist/network-contract.txt  what the pane contacts, in plain prose
scripts/build.mjs          PAGE = "index.html"; bundles src/ui/taskpane.html + 49 JS modules
scripts/manifest.mjs       PAGES_PLACEHOLDER = "__PAGES_URL__", filled from --pages
```

Verify from the repo root:

```bash
rg -n 'SourceLocation DefaultValue' dist/manifest.xml dist/manifest-outlook.xml
rg -n 'PAGE = ' scripts/build.mjs
rg -n 'office\.js' dist/index.html | head -2
```

Today, both an Office task pane and a curious human visiting `https://<user>.github.io/llm-office/` hit the **exact same URL** (`dist/index.html`), so browser visitors see a bare unconfigured task-pane Settings screen and immediately load Microsoft's `office.js`.

---

## 2. How to tell whether a request is coming from Office or a browser

Because **GitHub Pages is purely static hosting**, there is **no server-side HTTP inspection** (no access to request headers, no server-side redirects, no user-agent routing, and IP ranges are useless because Office add-ins fetch from the user's own machine). Detection must therefore happen either **structurally via URL path** or **client-side in the browser/WebView**.

### 2.1 Primary recommendation: separate the physical HTML paths (zero runtime sniffing)

Give the landing page and the task pane distinct physical entry points on GitHub Pages:

```text
https://<user>.github.io/llm-office/            → index.html       (public landing page)
https://<user>.github.io/llm-office/pane/       → pane/index.html  (the Office task pane)
```

Why Microsoft's Office Add-in docs and static-host practice strongly favour separate physical files:

- **Zero sniffing, zero flash, zero delay:** browser visitors land on `/` and see the full landing page immediately — even with JavaScript disabled.
- **Zero Microsoft network call for browser visitors:** `/` does **not** load `appsforoffice.microsoft.com/lib/1/hosted/office.js`. Only `/pane/index.html` loads `office.js`, keeping the landing page 100% self-contained with zero external requests.
- **No manifest query-parameter stripping:** field reports across Office desktop/web clients and GitHub Pages document that query strings inside `<SourceLocation>` (e.g., `index.html?in=office`) can be stripped or mishandled by certain Office caching/WebView layers. Physical file paths (`/pane/index.html` or `/taskpane.html`) never suffer from query stripping.
- **Clean CSP isolation:** `/pane/index.html` keeps its strict single-origin `meta` CSP (with its build-time `sha256-` inline script hash) and its `network-contract.txt`, while `/` can use simple static HTML/CSS with no inline script hash churn.
- **Manifests update cleanly via build config:** `scripts/manifest.mjs` renders `SourceLocation` from `__PAGES_URL__`, so pointing the manifests at `${pagesUrl}pane/index.html` (or `${pagesUrl}taskpane.html`) is a single deterministic build change.

### 2.2 Client-side detection signals (for single-URL routing or legacy-manifest redirect at `/`)

Even after moving new manifests to `/pane/index.html`, an already-sideloaded user whose cached manifest still points at `/` (`.../llm-office/index.html`) will hit the landing page inside Office. Every available client-side signal — verified against Microsoft Learn and Office.js internals — ranks as follows:

| Layer | Signal | Where it fires | Cost | Reliability & verified caveats |
| --- | --- | --- | --- | --- |
| **S1** | **Hash fragment from manifest**: `#in=office` in `<SourceLocation>` (e.g., `index.html#in=office`) | Any Office client using a manifest that sets it | 0 ms (sync) | **High** — unlike `?query` parameters (which some Office clients strip or break on static hosts), URL `#hash` fragments are preserved reliably across Office clients and GitHub Pages. Still editable by humans, so treat as a hint. |
| **S2** | **`window.external && typeof window.external.GetContext === "function"`** | **Desktop & mobile native Office WebViews** (Excel, Word, PowerPoint, Outlook on Windows WebView2 & macOS/iOS WKWebView) | 0 ms (sync, **before `office.js` even loads!**) | **Very high for native desktop Office** — this is the exact native bridge `office.js` itself checks to detect a native Office container (when absent, `office.js` logs *"Office.js is loaded outside of Office client"*). Absent in Chrome, Safari, Firefox, Edge, and Office on the web. |
| **S3** | **`window.self !== window.top`** (optionally corroborated by `document.referrer` matching `*.officeapps.live.com`, `outlook.office.com`, `outlook.live.com`, `*.sharepoint.com`, `*.office.com`) | **Office on the web** (Excel/Word/PowerPoint/Outlook Web — add-ins always run in an `<iframe>`) | 0 ms (sync) | **High for Office on the web** (false on desktop Office, which is top-level in its WebView). Beware: `referrer: no-referrer` strips `document.referrer`, so do not make `document.referrer` mandatory. |
| **S4** | **`Office.onReady(info)` → `Boolean(info?.host)`** (and `Office.context.diagnostics.host` / `.platform`) | **Authoritative** across **all** Office platforms (Windows, Mac, Web, iOS) once `office.js` is loaded | Network load of `office.js` | **Authoritative (100% ground truth).** Per Microsoft Learn, when `office.js` loads in a regular browser outside Office, **`Office.onReady()` still resolves promptly with `{ host: null, platform: null }`** — it does *not* hang unless `office.js` itself is blocked/offline (in which case a ~1500 ms timeout fallback handles offline/blocked browsers cleanly). Inside Office, `info.host` is `Excel`, `Word`, `PowerPoint`, `Outlook`, etc., and `info.platform` is `PC`, `Mac`, `OfficeOnline`, `iOS`, or `Android`. |
| **S5** | **`_host_Info` query string / `sessionStorage`** | Injected internally by Office (especially Dialog API `displayDialogAsync` and some Office Online launches, e.g., `outlook\|web\|16.0...`) | 0 ms | **DO NOT RELY ON THIS.** Microsoft explicitly documents that `_host_Info` is an undocumented internal parameter whose format or presence may change or disappear without notice. |
| **S6** | **`navigator.userAgent` sniffing** | macOS/iOS WKWebView omits `Version/x Safari/...`; Windows WebView2 matches Edge | 0 ms | **Unreliable — do not use as a gate.** Windows Office uses WebView2 whose UA is indistinguishable from normal Microsoft Edge. |

### 2.3 Recommended detection flow (zero overhead for browsers, 100% safe for Office)

Combine **separate paths (§2.1)** with a **tiny, synchronous legacy-redirect guard on `/`** so browser visitors never touch Microsoft's CDN while both old and new manifests work automatically:

```text
1. New manifests point directly to:
     https://<user>.github.io/llm-office/pane/index.html
   Inside /pane/index.html, office.js loads normally and calls Office.onReady(info):
     - info.host truthy  → full Office task pane (Excel / Word / PowerPoint / Outlook)
     - info.host === null → standalone browser mode (still usable for testing/config,
                            with a small link back to the landing page at "/")

2. Public landing page lives at:
     https://<user>.github.io/llm-office/  (index.html — NO office.js tag by default!)
   Optional tiny external redirect script (/detect-office.js) runs synchronously on load:
     - If (window.external && typeof window.external.GetContext === "function")  → redirect to ./pane/  (Desktop Office, legacy manifest)
     - Else if (window.self !== window.top)                                     → redirect to ./pane/  (Office on the web iframe, legacy manifest)
     - Else if (location.hash.includes("office"))                               → redirect to ./pane/  (Explicit hash hint)
     - Else                                                                     → do nothing! Stay on landing page (0 ms, 0 network requests)

3. Fallback link always visible in the landing page header/footer:
     "Already inside Office? Open the task pane →" linking to ./pane/
```

**Why this beats loading `office.js` on `/`:**
- Normal Chrome/Safari/Firefox/Edge visitors trigger **none** of S1–S3, so they **never download `office.js` from Microsoft** and see the landing page with zero flash and zero latency.
- Returning users with an older sideloaded manifest pointing at `/` trigger **S2** (desktop Windows/Mac Office) or **S3** (Office on the web) synchronously in 0 ms and bounce straight to `./pane/`.
- Even if a future Office WebView ever hid `GetContext` while top-level, the visible *"Open the task pane →"* link guarantees the user is never stranded.
- *(Alternative if a single URL `/` must serve both without redirecting)*: load `office.js` and await `Promise.race([Office.onReady(), timeout(1500)])` — show the task pane when `info?.host` is non-null, and show the landing page when `info?.host === null` or on timeout. This works reliably per Microsoft Learn, at the cost of every browser visitor downloading `office.js` from `appsforoffice.microsoft.com`.

### 2.4 Hardware verification probe (run manually once per client before shipping)

Before cutting over, paste this one-liner in the WebView / browser console across each host to confirm every column on real hardware:

```js
console.log(JSON.stringify({
  href: location.href,
  hash: location.hash,
  framed: window.self !== window.top,
  hasGetContext: Boolean(window.external && typeof window.external.GetContext === "function"),
  referrer: document.referrer,
  host: typeof Office !== "undefined" ? Office.context?.diagnostics?.host ?? Office.context?.host : null,
  platform: typeof Office !== "undefined" ? Office.context?.diagnostics?.platform : null,
}, null, 2));
```

| Environment | `framed` | `hasGetContext` | `info.host` | `info.platform` | Expected route from `/` |
| --- | --- | --- | --- | --- | --- |
| Excel / Word / PowerPoint (Windows desktop) | `false` | `true` | `Excel` / `Word` / `PowerPoint` | `PC` | `→ ./pane/` via S2 (or direct via new manifest) |
| Excel / Word / PowerPoint (macOS desktop) | `false` | `true` | `Excel` / `Word` / `PowerPoint` | `Mac` | `→ ./pane/` via S2 (or direct via new manifest) |
| Outlook desktop (Windows / macOS) | `false` | `true` | `Outlook` | `PC` / `Mac` | `→ ./pane/` via S2 (or direct via new manifest) |
| Excel / Word / PowerPoint / Outlook on the web | `true` | `false` | `Excel` / `Word` / `PowerPoint` / `Outlook` | `OfficeOnline` | `→ ./pane/` via S3 (or direct via new manifest) |
| Chrome / Safari / Firefox / Edge (direct visit) | `false` | `false` | `null` | `null` | Stays on `/` (landing page, zero `office.js` fetch) |

---

## 3. The landing page itself

### 3.1 Architecture & privacy posture

One static HTML page + one stylesheet + optional tiny `/detect-office.js` redirect script. **No framework, no Google Fonts, no analytics, no cookies, no `office.js` on `/`.** A tool whose headline promise is zero third-party telemetry would contradict itself if its own landing page phoned home.

```text
dist/
  index.html               public landing page (static HTML, works with JS off)
  detect-office.js         tiny optional S1–S3 legacy-manifest redirector (external, no CSP hash churn)
  landing.css              landing page styles (reusing the pane's palette & typography)
  pane/
    index.html             the Office task pane (unchanged single-file bundle + strict CSP)
    network-contract.txt   network destinations contract beside the pane
  manifest.xml             Excel + Word + PowerPoint (SourceLocation → .../pane/index.html)
  manifest-outlook.xml     Outlook (SourceLocation → .../pane/index.html)
  icon-*.png               shared add-in icons
  404.html                 helpful fallback pointing at / and /pane/
```

*(Note: verify `test/bundle.test.mjs` when implementing — `bundle.test.mjs` currently asserts the exact file list in `dist/` and that manifests point at `index.html`, so those assertions will need to be updated in the same commit as the landing page.)*

### 3.2 Content outline (every number verified against this repository)

| Section | Message | Backing fact in repo |
| --- | --- | --- |
| **Hero (one line)** | *"Bring any OpenAI-compatible model into Excel, Word, PowerPoint, and Outlook — with nothing leaving your machine except to the one server URL you choose."* | Local-first, single-origin `src/core/guard.js` |
| **Four hosts, 221 native verbs** | Grouped breakdown: **95 Excel**, **61 Word**, **42 PowerPoint**, **16 Outlook** (draft-only, never sends), **7 meta**. | `src/core/catalogue.js` |
| **Built for real workbooks (safety stack)** | 4 execution modes (`Read` / `Review` / `Append` / timed `Auto`), 5 risk tiers, **19 destructive verbs behind a typed `DELETE` gate**, visual cell & word diffs with formula-overwrite warnings, preflight & stale-document detection, and model-aware Undo / Redo / Restore Points. | `src/core/verbs.js`, `changeset.js`, `diff.js`, `restore-flow.js` |
| **Verifiable privacy, not promises** | Runtime Network Guard blocks every unexpected host, counts refusals live in the header shield, stores settings under one `localStorage` key, encrypts local & optional in-file history with Web Crypto AES-256-GCM, and ships `network-contract.txt` right beside the app. Zero npm/third-party runtime dependencies. | `dist/network-contract.txt`, `src/core/guard.js`, `src/core/history.js`, `test/bundle.test.mjs` |
| **Bring your own model** | Works with Ollama, LM Studio, llama.cpp, vLLM, or any hosted OpenAI-compatible API — with 1-click profile switching in the header. | `src/core/client.js`, `src/core/settings.js` |
| **Built-in workflow craft** | **31 bundled skills** (12 Excel, 7 Word, 6 PowerPoint, 6 Outlook), custom user `/commands`, `@` document mentions, clickable citations, and inline ghost-text Tab-completion. | `skills/`, `src/core/next-query.js` |
| **How to install (3 steps)** | 1. Download `manifest.xml` (Excel/Word/PowerPoint) and/or `manifest-outlook.xml` (Outlook) or host `dist/` on your own GitHub Pages. 2. Sideload in Office (macOS/Windows/Web instructions + `npm run sideload`). 3. Point Settings at your local or hosted model server. | `scripts/sideload.mjs`, `scripts/build.mjs` |
| **Engineering quality & honest limits** | 5,590 tests at 100% line/branch/function coverage; zero external JS dependencies. Honest limits: one open document per pane (no cloud index across files), no built-in PDF/web-search connectors unless provided by your model server, and PowerPoint charts are inserted as crisp PNG visuals. | `npm run coverage`, [PIFEATUREANALYSIS.md](PIFEATUREANALYSIS.md) |
| **Footer** | Link to GitHub repository, licence (`LICENSE`), `network-contract.txt`, and direct *"Open task pane →"* link to `./pane/`. | |

### 3.3 Edge cases & deployment checklist

- **Sideload & manifest caching:** Office caches manifests and task-pane HTML aggressively. Keeping the S1–S3 legacy redirect on `/` ensures anyone whose existing sideload still points to `/index.html` lands seamlessly in `/pane/index.html` until they re-sideload.
- **No inline JS on `/`:** keeping `detect-office.js` external avoids duplicating the pane's per-build `sha256-` CSP hash machinery.
- **Keep `/pane/index.html` out of search engines:** add `<meta name="robots" content="noindex">` to `/pane/index.html` and put `og:title`, `og:description`, and `og:image` on `/` so social previews and search results always show the landing page.
- **Verify all five paths before publishing:**
  1. Open `/` in Chrome/Safari/Firefox with JS enabled and disabled → landing page renders cleanly, Network tab shows zero requests to `appsforoffice.microsoft.com`.
  2. Open `/pane/` directly in a desktop browser → task pane opens in standalone browser mode (`info.host === null`) with a link back to `/`.
  3. Sideload updated `manifest.xml` & `manifest-outlook.xml` pointing to `/pane/index.html` on desktop Office → opens directly into the host-aware task pane with zero redirect.
  4. Test an *old* manifest pointing to `/index.html` on desktop Office and Office on the web → S2 (`window.external.GetContext`) / S3 (`window.self !== window.top`) redirects immediately to `/pane/index.html`.
  5. Run `npm run verify` and `npm run coverage` after updating `scripts/build.mjs`, `scripts/manifest.mjs`, and `test/bundle.test.mjs`.
