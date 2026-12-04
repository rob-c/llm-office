---
title: "A text attachment crashed every send: the image helper took the file's contents"
kind: "gotcha"
summary: "Attaching a non-empty text file threw on send: the pane used the image helper for a text file, so `images.map` ran on a string. Use `attachedText(name, text)`."
tags: [attachments, vision, send, bug, testing, gotcha]
created: "2026-12-04T00:44:29.936Z"
updated: "2026-12-04T00:44:29.936Z"
---
Attaching a file and sending a message used to throw, every time, for any non-empty text file: `send()` built the message with `attachmentMessage(a.name, a.text)` — the *image* helper, whose second argument is a list of image URLs — so a file's contents arrived as a string and `images.map` blew up inside `core/vision.js`. The composer looked fine; the turn never left the pane.

```text
a text attachment   →  attachedText(name, text)      "[Attached file: figures.csv] ```csv …"
an attached image   →  imageMessage(capture)         a user message with an image_url part
a prompt with images→  attachmentMessage(text, [url]) only when there are *images*
```

## What each helper is for, and the shape it wants

- `attachedText(name, text)` — one text file as a named, fenced block, cut at 20 000 characters with a note. Its fence is longer than any run of backticks in the file, so the file cannot close it early. This is what a CSV or `.md` attachment wants.
- `imageMessage(capture)` — a capture the pane made, with the caption that tells `isCapture` it is not the user's own picture.
- `attachmentMessage(text, images)` — a typed prompt plus zero or more *image* data URLs. With no images it is plain text; the second argument is only ever a list.

## Why it survived review

The call site reads plausibly — `attachmentMessage(name, contents)` — and nothing type-checks it. It took a scenario that actually attached a file and pressed Enter: `support/pane/office-history.mjs` sets `#attach-file.files`, dispatches `change`, sends, and then asserts the posted body contains the file's text.

## The rule

A helper whose second parameter defaults to `[]` and is used as a list will throw on a string, and nothing warns you until something passes one. When two helpers in one module take "text and some attachments", name them for the shape — `attachedText` for a file, `attachmentMessage` for images — and check the call site against the signature rather than against the variable names.
