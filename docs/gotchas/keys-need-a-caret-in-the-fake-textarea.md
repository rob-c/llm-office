---
title: "Keys need a caret in the fake textarea, and an unreadable file used to crash the pane"
kind: "gotcha"
summary: "The fake textarea keeps no selection, so ArrowUp recall and Right-Arrow completion need selectionStart/selectionEnd set by hand; and a FileReader whose onerror fires used to crash the pane."
tags: [pane, composer, harness, keyboard, gotcha]
created: "2026-12-05T16:43:58.695Z"
updated: "2026-12-05T16:43:58.695Z"
---
A `FileReader` that fires `onerror` used to reject out of `handleAttachmentFiles` into nothing, so a pasted file the browser had already let go of (an evicted blob, a corrupt image) made the pane stop listening and say nothing. It is caught now and reported in the transcript. The test that found it also had to learn two harness facts that make a real-keyboard scenario possible at all.

```text
fake textarea            selectionStart/selectionEnd are undefined
  → ArrowUp recall      needs  textarea.selectionStart === 0
  → ArrowRight complete needs  selectionStart === selectionEnd === value.length
  so the scenario sets  box.selectionStart = box.selectionEnd = at   before pressing

Node has File, not FileReader
  → the page is given one: a class with readAsDataURL that calls onload or onerror
```

## Writing a keyboard scenario

```js
const caret = (at) => { const box = composer(); box.selectionStart = at; box.selectionEnd = at; };
typeInto(composer(), "");
caret(0);                          // caret at the start: ArrowUp is allowed to recall
pressKey(composer(), "ArrowUp");
```

## Why it is worth it

Before this, Enter was the only key any scenario pressed, so the composer's whole history walk, its ghost-text acceptance and every attachment path were dark. Pressing keys the way a person does reaches them without a browser, and it found a crash that no amount of reading the source had.
