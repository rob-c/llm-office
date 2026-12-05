---
title: "A turn that asks a question never settles, and popup rows answer mousedown"
kind: "gotcha"
summary: "A turn that calls meta.ask_person never settles — send it without waiting, answer the card, then wait; and popup rows answer mousedown, not click."
tags: [testing, app-js, scenarios, composer, ask-card, gotcha]
created: "2026-12-04T00:40:14.315Z"
updated: "2026-12-04T00:40:14.315Z"
---
A turn that calls `meta.ask_person` does **not** finish: the tool call resolves only when a person clicks an answer, so `state.streaming` stays true and the send button stays disabled. A scenario that drives the ask card must therefore send the message without waiting for the turn, answer the card, and only then wait for it to settle — otherwise the wait fails on a turn that is waiting for the harness.

```text
typeInto(composer, "which colour?");  pressKey(composer, "Enter")
        │
        ├─ await settled(document)        ✗ hangs: the turn is waiting for a person
        └─ await waitFor(card) → click → await settled(document)   ✓
```

## The other two facts that cost a run each

- **Popup rows answer `mousedown`, not `click`.** The slash palette and the @mention menu use `onmousedown` on purpose — it fires before focus leaves the textarea — so `element.click()` in the fake DOM (which dispatches a `click`) does nothing. Dispatch `{ type: "mousedown" }` and the row is chosen.
- **A menu that is still open eats the next bare key.** Enter accepts the highlighted row instead of sending, and ArrowUp moves the highlight instead of recalling a prompt. Press Escape between an interaction with a menu and the next assertion about the composer.

## What the scenario needs that the plain-page ones do not

- `globalThis.__LLM_OFFICE_SKILLS__ = [{ name, description, hosts }]`, because the build inlines the bundled skills into the page and a scenario is not a build. Without it the Skills button never appears.
- An adapter (`officeGlobal`), because @mentions resolve against the document's own parts — no adapter, no names to offer.
- `_names` on the double, matching what the mention menu should list.

`app.js` went from 73% to 78% lines with this one scenario (`support/pane/office-composer.mjs`).
