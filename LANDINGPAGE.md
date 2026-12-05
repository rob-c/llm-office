# LANDING PAGE — telling Office apart from a browser, and what the page should say

**Two questions, answered here.** (1) How does a static GitHub Pages site work out whether the
request is an Office add-in frame or a browser? (2) What does the landing page say, and where does
it live so the pane keeps working?

No code was changed for this document. Every path, URL and flag quoted below is checked against
this tree; the commands that check them are given.

---

## 1. What the site is today (verified)

```text
dist/index.html            the pane — one static page, inline script, Office.js from
                           https://appsforoffice.microsoft.com/lib/1.1/hosted/office.js
dist/manifest.xml          Excel + Word + PowerPoint; SourceLocation .../llm-office/index.html
dist/manifest-outlook.xml  Outlook; SourceLocation .../llm-office/index.html
dist/network-contract.txt  what the page contacts, in prose
scripts/build.mjs          PAGE = "index.html"; reads src/ui/taskpane.html as the template
scripts/manifest.mjs       PAGES_PLACEHOLDER = "__PAGES_URL__", filled from --pages
```

Checks:

```bash
rg -n 'SourceLocation DefaultValue' dist/manifest.xml dist/manifest-outlook.xml
rg -n 'PAGE = ' scripts/build.mjs
rg -n 'office.js' dist/index.html | head -2
```

So the add-in and any browser visitor currently land on **the same URL**. That is the problem to
solve, and it has a structural answer that costs nothing at runtime.

---

## 2. The answer: separate the paths, then detect as a hint

### 2.1 Primary — do not detect at all (recommended)

Give the pane and the landing page different paths:

```text
https://<user>.github.io/llm-office/            → the landing page   (index.html)
https://<user>.github.io/llm-office/pane/       → the pane           (pane/index.html)
```

- GitHub Pages serves `index.html` for `/`, so a browser visitor gets the landing page by
  construction. No sniffing, no flash of the wrong UI, no failure mode.
- The manifests point at the pane path. `SourceLocation` is rendered from `--pages`
  (`scripts/manifest.mjs:51` fills `__PAGES_URL__`), so this is a build-flag change, not a hand
  edit of an XML file that the build would overwrite.
- The pane keeps its own CSP and its own `network-contract.txt` beside it; the landing page can
  have a looser, simpler policy because it runs nothing sensitive.
- A bookmark or a stale sideload pointing at `/` still works if `/` offers a one-line link
  ("Opening the add-in? The task pane is at /pane/") or a `meta refresh` guarded by the detection
  in 2.2.

This is what every shipping add-in I know of does, and it is the only approach whose behaviour
does not depend on an undocumented User-Agent.

### 2.2 Secondary — detection, when one URL must serve both

If the pane must stay at `/`, decide in this order. Each layer states what it *proves*, because
the temptation is to treat a heuristic as a fact.

| # | Check | What it proves | Cost | Reliability |
| --- | --- | --- | --- | --- |
| L1 | **A query parameter the manifest puts there** — set `SourceLocation` to `.../index.html?in=office` | That the page was opened from *our* manifest. It is under our control and survives without any sniffing | zero | high, but the URL is editable by a person, so it is a hint, not proof |
| L2 | **`Office.onReady()` resolves with a host** — load `office.js`, race it against a ~1200 ms timer | That an Office host is present and answering. This is the only *authoritative* browser-side signal | ~1.2 s in the browser case, 0 in Office | high inside Office; the timeout is the false-negative case |
| L3 | **`window.self !== window.top`** | Office on the **web** (OWA, Excel for the web, PowerPoint for the web): the add-in is framed | zero | high for web, says nothing about desktop |
| L4 | **`document.referrer`** — the Office web hosts (`*.officeapps.live.com`, `outlook.office.com`, `*.sharepoint.com`) | Corroborates L3; `navigator.referrer` is set to `no-referrer` in this page's CSP, so check before relying on it | zero | medium |
| L5 | **User-Agent** — macOS and iOS WKWebView send `AppleWebKit/605.1.15 (KHTML, like Gecko)` **without** the `Version/x Safari/605.1.15` pair that Safari appends; Windows Office uses WebView2, whose UA is indistinguishable from Microsoft Edge | A WebView on Apple platforms. On Windows it proves nothing at all | zero | medium on macOS/iOS, **useless on Windows** |
| L6 | **Missing ambient API** — `navigator.share`, `window.open` behaving oddly, `window.outerWidth === 0`, `screen.width` oddities | Nothing reliable; webviews differ per platform and per Office build | zero | low |

**The decision:** L1 + L2, with L3/L4 to label the *host* line in the UI ("Excel for the web"),
and never L5/L6 as a gate. If the check is wrong in the browser direction, a person sees the
landing page instead of their pane — recoverable. Wrong in the Office direction, they see a
marketing page with no way to the tool — not recoverable, so the fallback must always offer a
link to the pane.

A sketch of the decision, in words rather than code:

```text
on load:
  if location.search has in=office            → pane            (L1, zero cost)
  else if window.self !== window.top           → pane            (L3, Office on the web)
  else race Office.onReady() vs 1200 ms
        resolved with a host                   → pane            (L2)
        timed out / rejected / Office missing  → landing page    (browser)
  the landing page always carries a visible "Open the task pane" link
```

**What cannot work, so nobody tries it:** server-side detection (GitHub Pages serves static files
and no headers you control), IP ranges (Office add-ins fetch from the user's own machine),
`Accept` headers, and `Office.context` before `office.js` has loaded — the object does not exist
until the script does.

### 2.3 A probe to fill in the blanks on real hardware (do this once, by hand)

Paste this into the console in each environment — Word/Excel/PowerPoint on Windows, the same on
macOS, OWA in a browser, and Safari/Chrome/Firefox as the browser baseline — and record the row.
This is measurement, not code: nothing in the repository changes.

```js
console.log(JSON.stringify({
  href: location.href,
  ua: navigator.userAgent,
  framed: window.self !== window.top,
  referrer: document.referrer,
  outerWidth: window.outerWidth,
  inOffice: typeof Office !== "undefined",
  host: typeof Office !== "undefined" ? Office.context?.host : null,
  platform: typeof Office !== "undefined" ? Office.context?.diagnostics?.platform : null,
}, null, 2));
```

| Environment | `framed` | UA tells | `Office.context.host` | Notes |
| --- | --- | --- | --- | --- |
| Word, Windows | ? | ? | ? | fill in |
| Word, macOS | ? | ? | ? | fill in |
| Excel for the web | ? | ? | ? | fill in |
| Outlook desktop | ? | ? | ? | fill in |
| Chrome / Safari / Firefox | false | — | undefined | the baseline row |

---

## 3. The landing page itself

### 3.1 Shape

One page, no framework, no analytics, no cookies. It is the shop window for a tool whose entire
argument is that it does not phone home — a page that does would contradict the product.

```text
/                     index.html      the landing page (static, works with JS off)
/pane/                pane/index.html the add-in, unchanged, own CSP and network-contract.txt
/assets/              css, the logo svg, screenshots, og.png
/404.html             "not here — the pane is at /pane/, the project is at /"
/robots.txt           allow all; point at the sitemap
/sitemap.xml
```

Keep the landing page **JS-optional**: it is static HTML with a stylesheet. The only script, if
any, is the L1–L3 detection above, in an external file so the page's CSP needs no per-build hash
(the pane's CSP is a `meta` element with a `sha256-` hash because GitHub Pages sends no headers —
`dist/index.html:7-10` — and every rebuild invalidates that hash; a landing page that avoids
inline script avoids that trap entirely).

### 3.2 Content, in order, with the claims that are true

Every number below is from the catalogue and reproducible:

| Section | What it says | The fact behind it |
| --- | --- | --- |
| One line | "A model of your choice, working inside Excel, Word, PowerPoint and Outlook — and nothing of yours leaving the machine it does not have to." | local-first, one allowed origin |
| What it does | group the **221 verbs** by host: 95 Excel, 61 Word, 42 PowerPoint, 16 Outlook, 7 meta | `src/core/catalogue.js` |
| Why it is safe to point at a real workbook | four modes; **19 destructive verbs** behind a typed DELETE; preflight; stale detection; undo journal; every refusal a code with a sentence | `verbs.js` risk table, `changeset.js` |
| Proof, not promises | "It contacts exactly two URLs: your server's `/models` and `/chat/completions`. The full contract is a text file next to the app." | `dist/network-contract.txt` |
| Bring your own model | any OpenAI-compatible server: local llama.cpp, LM Studio, vLLM, or a hosted API | `src/core/client.js` |
| The skills | 32 playbooks, `/` commands, `@` mentions, ghost-text completion | `skills/` |
| Where it runs | Excel, Word, PowerPoint (desktop + web), Outlook — with the Outlook rule stated: **drafts, never sends** | the two manifests |
| Install | three steps: publish `dist/` to Pages, sideload the manifest, enter a server URL — with a screenshot per host | `scripts/sideload.mjs` |
| One honest limitation | "No telemetry, no account, no cloud index of your documents — and no multi-file reasoning across workbooks." | see PIFEATUREANALYSIS.md §4 |
| Footer | licence (the repo's own licence, `LICENSE`), no tracker, a link to the pane and to the source | |

### 3.3 Things that will bite

- **Sideload caching.** Office caches the add-in's page aggressively. Moving the pane to `/pane/`
  means re-sideloading the manifest, and anyone with the old manifest keeps the old URL — so `/`
  must never 404 for a returning user; hence the link (or the detection) in 2.1.
- **The CSP hash.** The pane's inline script is allow-listed by hash in a `meta` CSP. Any landing
  page that inlines script inherits that chore; keep landing JS external and hash-free.
- **GitHub Pages and `?` parameters.** Static hosting preserves query strings, so L1 works — but
  the page must not depend on them existing, because a person may type the URL.
- **Crawlers and social previews.** Bots will hit the landing page, never the pane. That is the
  right way round: `og:image`, `<title>` and a description belong on `/`, and `robots.txt` should
  not point at `/pane/`.
- **No `no-referrer` on the landing page.** The pane sets `referrer: no-referrer` deliberately;
  the landing page may want the opposite (analytics-free referrer reporting is still useful for
  "did this link come from the sideload guide?"). Decide once, and say why in a comment.

### 3.4 What to verify before publishing

1. `npm run build` then serve `dist/` and open `/` in a browser: landing, no console errors, JS
   off still readable.
2. Open `/pane/` in the same browser: the pane renders and its Settings screen appears (it will
   say "Not configured", which is correct outside Office).
3. Sideload the rebuilt manifest into Word and Excel: the pane opens from `/pane/`, and the
   toolbox badge shows the host and its verb count.
4. In Word for the web, open the add-in: `window.self !== window.top` is true, so the pane is
   chosen without waiting for the 1.2 s timer.
5. Old manifest, new site: a sideload pointing at `/` must still reach the pane — check the link
   or the detection path, whichever you chose.
