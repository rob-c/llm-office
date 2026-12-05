---
title: "One origin after load: which features the network contract forbids"
kind: "rule"
summary: "The contract is one origin after load — the configured LLM — so Graph, OAuth, telemetry, web search and cloud sync break it while a hosted model does not."
tags: [policy, guard, contract, features, rule]
created: "2026-12-05T21:36:44.904Z"
updated: "2026-12-05T21:36:44.904Z"
---
The pane's contract is not "no third party" — it is **exactly one origin after load, and it is the one typed into Settings**. That distinction decides which features are buildable. `src/core/contract.js:26-30` lists three URLs and no more: Office.js and its origin (both load-time scripts) and the bundler's placeholder origin, marked inert and never fetched. `src/core/guard.js` refuses fetch, XHR, WebSocket, EventSource, sendBeacon and RTCPeerConnection unless the origin is the configured one, and refuses redirects.

```text
allowed                              forbidden after load
load: this page + Office.js          login.microsoftonline.com / graph.microsoft.com
after: {base}/models                 any telemetry, analytics, crash report, update check
       {base}/chat/completions       fonts, images, CDN assets, a chart service
                                     WebSocket or EventSource of any kind
                                     any 302 from the configured origin
```

## Feature classes that break it

Multi-document context (Graph + OAuth), sign-in or entitlement, a remote admin console, cloud conversation sync, sensitivity labels, web search, telemetry/flags, update pings, remote rendering, hosted transcription, share-to-Teams, presence. Each needs a second origin the vendor controls, or a token whose refresh endpoint is one.

## What does not break it

**A hosted model** — Claude, GPT, Groq, OpenRouter — because the guard reserves exactly one origin and that origin is the person's choice. Nor does anything local: explain-selection, plan-before-change, risk gates, the undo journal, convention learning.

## Two traps to state on a landing page

A provider that **redirects** is refused by design (`redirect: "error"`), and a provider needing **OAuth** (Azure OpenAI via Entra, Bedrock SigV4, Vertex) needs a second origin. A static key works; a refresh flow does not; the supported shape is a local relay on loopback, which `connect-src` allows by design.
