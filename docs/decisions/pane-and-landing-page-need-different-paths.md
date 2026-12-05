---
title: "The pane and a landing page need different paths, not URL sniffing"
kind: "decision"
summary: "Put the landing page at `/` and the pane at `/pane/`; `SourceLocation` is rendered from `--pages`, and sniffing one URL cannot be authoritative on a static host."
tags: [landing, manifests, github-pages, office-addin, decision]
created: "2026-12-05T20:51:40.428Z"
updated: "2026-12-05T20:51:40.428Z"
---
The task pane and any landing page must live at **different paths**, because GitHub Pages already serves `index.html` for `/` and an add-in that sniffs its own URL to decide what to be has a failure mode with no recovery: inside Office, a wrong guess shows a marketing page with no way to the tool. Today both land on `/llm-office/index.html` — the pane — because that is what `dist/manifest.xml` and `dist/manifest-outlook.xml` name in `SourceLocation`.

```text
/llm-office/          → landing page   (index.html, static, works with JS off)
/llm-office/pane/     → the pane       (pane/index.html, its own CSP + network-contract.txt)

SourceLocation is rendered, not written: scripts/manifest.mjs:51 fills __PAGES_URL__
from --pages, so repointing the manifests is a build flag, not an XML edit.
```

## Why not detect instead

Detection cannot be authoritative from a static host: GitHub Pages sends no headers you control, the add-ins fetch from the user's own machine so IP ranges say nothing, and Windows Office runs in WebView2 whose User-Agent is indistinguishable from Microsoft Edge. The only real signal is `Office.onReady()`, which costs a 1.2 s timeout in a browser. Use it as a hint (plus a `?in=office` the manifest appends, and `window.self !== window.top` for Office on the web), and always leave a visible link to the pane.

## Rejected

One URL, detected: costs first-paint latency, depends on undocumented behaviour, and fails toward hiding the product.
