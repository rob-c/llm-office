---
title: "Captures reach the model, but nothing knows whether the model can see"
kind: "discovery"
summary: "Excel and PowerPoint captures are sent as image_url user messages inside the same chat request; Word cannot render, and `canSee`/`visionAllowed` are wired to nothing so text-only models receive images anyway."
tags: [vision, capture, contract, defects, discovery]
created: "2026-12-06T12:04:45.007Z"
updated: "2026-12-06T12:04:45.007Z"
---
Captures **do** reach a vision model — `excel.capture_range` renders with `range.getImage()` and `ppt.capture_slide` with `slide.getImageAsBase64()`, `src/core/vision.js` validates the PNG, and `agent.js:316-322` sends it as an **`image_url` part of a user message** after the tool results, because an OpenAI-compatible gateway refuses images inside a tool message. Word cannot: `word.capture_page` refuses by name, as Word has no render API. None of it adds an origin.

```text
capture verb → base64 PNG → acceptCapture (≤768 KB, PNG dims from the IHDR)
            → text summary in the tool result + the image queued
            → user message: [{type:"text"}, {type:"image_url", image_url:{url:"data:image/png;base64,…"}}]
            → POST {base}/chat/completions   ← the same request, the same origin
```

## The five defects worth acting on

1. **`canSee()` is called only by its own test.** `runAgent`'s `visionAllowed` defaults to `true` (`agent.js:97`) and the pane's call site (`app.js:3635-3651`) never passes it, so `cannotSeeMessage` is unreachable and a text-only model is sent images anyway.
2. **An attachment is never size-checked** — `MAX_IMAGE_BYTES` guards captures only; `app.js:2782` pushes whatever FileReader produced.
3. **The trimmer is blind to images** — `tokensOf` counts `textOf` only, so a conversation with four captures looks empty and never gets trimmed.
4. **Excel's capture has no width argument**, so an oversized range fails with `TOO_LARGE` *after* the render.
5. **`network-contract.txt` does not say the pane can send a picture of your document** — a picture of a sheet shows hidden columns, comments and watermarks that the text promise ("the messages you type…") never covered. The address-inventory test cannot catch this, because it enumerates addresses, not payloads.

## The distinction to keep

The policy the project enforces is about **destinations**; the promise the person reads is about **content**. Only the first is tested.
