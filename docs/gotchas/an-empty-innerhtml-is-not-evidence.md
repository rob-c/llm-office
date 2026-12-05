---
title: "An empty innerHTML from the fake DOM is not evidence of anything"
kind: "gotcha"
summary: "The fake DOM's innerHTML only reflects `html:` assignments, so appended children read as \"\" — three attempts at ghost text died on it; read textContent or childNodes instead."
tags: [fake-dom, harness, pane, ghost-text, gotcha]
created: "2026-12-05T17:24:14.983Z"
updated: "2026-12-05T17:24:14.983Z"
---
The fake DOM's `innerHTML` getter only returns markup that was assigned through `html:`; children appended as elements come back as `""`. Three times I concluded the pane's ghost-text suggestion was empty because `#ghost-layer.innerHTML` read empty, when the layer held three spans and the suggestion was right there. Read `textContent`.

```text
el.replaceChildren(span, span, span)      → el.innerHTML === ""
el.replaceChildren(span, span, span)      → el.textContent === "Summ arise the sales sheet Tab ⇥"
el = h("span", { html: LOGO_MARK_SVG })   → el.innerHTML === "<svg …>"
```

## What the ghost-text scenario needed, once it could see

```js
const ghostLayer = () => textOf(document.getElementById("ghost-layer"));
typeInto(composer(), "Summ");                      // history has "Summarise the sales sheet"
await waitFor(() => /arise the sales sheet/.test(ghostLayer()), "the suggestion");
pressKey(composer(), "Tab");                        // whole sentence
caret(composer().value.length); pressKey(composer(), "ArrowRight");   // one word
pressKey(composer(), "Escape");                     // put it away
```

The suggestion itself comes from `completeQuery({ draft, suggestions, slashCommands, history, turnCount })`: a prefix of an earlier prompt matches `history`, an empty box on turn 2+ proposes the top workflow suggestion, and `"/name"` completes a slash command.

## The general lesson

An empty string from a fake is not evidence. Before believing a negative, check the *other* accessor the DOM offers — `textContent`, `childNodes.length`, `children` — because a stub can implement one and not the other, and a wrong negative sends you looking for a bug in the code under test that is not there.
