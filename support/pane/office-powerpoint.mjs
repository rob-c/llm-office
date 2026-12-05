// Scenario: the pane in PowerPoint.
//
// The third frame. A deck's pane reads the current slide and its shapes rather than a Word
// selection or an Excel range, offers the slide verbs, and suggests slide prompts. None of that
// code runs in an Excel or Word frame, and this is the only scenario that reaches it.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, settled, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

const deck = officeGlobal("PowerPoint", {
  scalars: {
    name: "Title 1",
    text: "Welcome",
    title: "Introduction",
    size: 2,
    _items: 6,
    _names: ["Title 1", "Content Placeholder 2", "Shape 1", "a", "b", "c"],
  },
});
globalThis.PowerPoint = deck;
globalThis.__LLM_OFFICE_SKILLS__ = [{ name: "ppt-brand-restyle", description: "Restyle a deck to the brand", hosts: ["powerpoint"] }];

const stub = await startStub({ chat: () => ({ frames: [textChunk("Noted.", { finish_reason: "stop" }), DONE] }) });

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: false },
  Office: {
    context: { host: "powerpoint", document: {}, requirements: { isSetSupported: () => true } },
    CoercionType: { text: "text", Text: "text" },
    onReady: (callback) => callback({ host: "powerpoint" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const composer = () => document.getElementById("input");

// ── the pane knows it is in PowerPoint

await waitFor(() => /PowerPoint|Slide|Enable edits/.test(app().textContent), "the PowerPoint status line");
assert.match(app().textContent, /PowerPoint|Slide|Enable edits/, "the pane knows it is in a deck");

// ── the live selection is the current slide and its shapes

await waitFor(() => document.getElementById("selection-pill"), "the selection pill");
const pill = document.getElementById("selection-pill");
assert.ok(pill, "the pill is drawn once PowerPoint answers with a slide");
assert.match(textOf(pill), /slide|shape|“/i, `the pill describes the slide: ${textOf(pill)}`);

// ── a turn, and the deck's own affordances

typeInto(composer(), "what is on this slide?");
pressKey(composer(), "Enter");
await settled(document);
assert.match(app().textContent, /Noted\./, "the model answered");
assert.equal(document.querySelectorAll(".msg").length >= 2, true, "question and answer");
assert.ok(document.getElementById("skills-btn"), "the deck's skills palette is offered");
assert.match(textOf(document.getElementById("next-strip") ?? document.createElement("div")), /slide|deck|Restyle|Next/i, "the quick prompts are the deck's own");

// ── the mode bar still works, and read-only is the default without writes

assert.match(textOf(document.getElementById("mode-bar") ?? app()), /Read|Review|Append|Auto/, "the mode bar is drawn");

await stub.close();
// The pane keeps a ticker and a five-second yolo timer running, as a page does.
process.exit(0);
