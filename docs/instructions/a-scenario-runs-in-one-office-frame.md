---
title: "A pane scenario runs in one Office frame, and host-gated code needs that frame"
kind: "instruction"
summary: "Code gated on `state.hostKind` is only reachable from a scenario booted as that host: a Word frame (`Word` double + `onReady` naming word) covers the pane's Word selection pill, skills and prompts."
tags: [testing, app-js, word, scenarios, hosts, instruction]
created: "2026-12-04T09:52:00.962Z"
updated: "2026-12-04T09:52:00.962Z"
---
The pane is one bundle for three apps, and a scenario that runs it in an Excel frame never reaches the Word-only or PowerPoint-only code: the live selection pill reads `word.read_selection` and counts words, the skills palette is built from the host's bundled skills, and the next-query strip suggests the host's own prompts. Running the pane in a **Word** frame took `app.js` past another block of dead ranges with one scenario and no changes to the pane.

```text
scenario frame              what it reaches in app.js
  Excel + officeGlobal        the write paths, the review card, the undo bar
  Word  + officeGlobal        refreshLiveSelection's word branch, the pill, the host's
                              skills, the host's quick prompts  ← absent in an Excel frame
  PowerPoint + officeGlobal   refreshLiveSelection's ppt branch, slide shapes, notes
```

```js
globalThis.Word = officeGlobal("Word", {
  scalars: { style: "Heading 1", text: "Introduction", _items: 6,
             _names: ["Heading 1", "Body Text", "Caption", "a", "b", "c"] },
});
openPage({
  Office: { context: { host: "word", document: {}, requirements: { isSetSupported: () => true } },
            CoercionType: { text: "text", Text: "text" },
            onReady: (cb) => cb({ host: "word" }) },
});
```

## What the frame changes, and what it does not

- **The host is decided by `onReady`**, so the pane takes the Word branch at boot: `hostKind`, the tool set, the skills and the pill are all Word's.
- **The pill comes from the selection the host answers with**, and clicking it mutes (`class="off"`) and unmutes — the only route to `refreshLiveSelection`'s Word branch.
- **The tool count can be zero.** With requirements that do not match, `supportedVerbs` is empty and the badge reads "Enable edits" instead of "Word · 41": assert on what the pane says about the host, not on a number.

## The rule

A scenario's *frame* is part of what it covers. If a feature is gated on `state.hostKind`, only a scenario booted as that host reaches it — and the cheapest new scenario is a copy of an existing one with a different `Office` global, not a longer one.
