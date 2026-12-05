---
title: "replaceChildren(x, null) prints the word null, and the fake DOM must parse innerHTML"
kind: "gotcha"
summary: "Passing null as a child of replaceChildren/append renders the text \"null\" in the pane — build the list and spread it; the fake DOM parses innerHTML so tests see rendered Markdown."
tags: [dom, replacechildren, rendering, fake-dom, innerhtml, gotcha]
created: "2026-12-03T22:01:33.752Z"
updated: "2026-12-03T22:01:33.752Z"
---
`replaceChildren(node, condition ? other : null)` renders the word **null** in the pane, because the DOM converts a null child to a text node saying "null". It has shipped twice in `src/ui/app.js` — once in the original `listModels` catch, and again when the pane was rewritten — and both times a person would have read "The server answered 500. null" under an error.

```js
// wrong: appends a text node "null" whenever there is no hint
messages.replaceChildren(h("p", { class: "field-error" }, message), hint ? h("p", { class: "field-hint warn" }, hint) : null);

// right
const lines = [h("p", { class: "field-error" }, message)];
if (hint) lines.push(h("p", { class: "field-hint warn" }, hint));
messages.replaceChildren(...lines);
```

## The other half: innerHTML must be parsed

`renderAssistantBody` draws the model's answer with `node.innerHTML = renderMarkdown(text)`. A fake that stores the string and clears the children makes every assertion about "what the model said" pass vacuously.

```text
state.transcript[i].text ──renderAssistantBody──▶ node.innerHTML = renderMarkdown(text)
                                                          │
                        fake DOM without a parser ────────┴──▶ textContent = ""      (tests pass, prove nothing)
                        fake DOM with parseInto() ────────────▶ textContent = "the answer is forty-two"
                                                                querySelectorAll(".cite") finds the chips
```

`support/fake-dom.mjs` therefore parses tags, attributes, entities and self-closing elements into real fake nodes, so `textContent`, `querySelectorAll` and `getAttribute("data-anchor")` all work on rendered Markdown.

## What to check when a bubble looks empty

- Is the answer in `state.transcript[i].text`, or did it never arrive? `assistantBubble` re-renders from the transcript after every turn, so a bubble showing only `Thought (…)` means the text was empty at render time.
- A half-written stream is normal input for `renderMarkdown` (an open code fence, a table with only its header); it is tested directly in `test/citations.test.mjs`, not only through the pane.
