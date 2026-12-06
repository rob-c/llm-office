// Scenario: the pane in Word.
//
// One bundle serves three apps, and most of the pane's host-specific code is only reachable in
// the app it belongs to: the Word selection pill, the Word tool set, and the live-selection
// context that rides along with a message. This runs the pane in a Word frame against the
// permissive Word double.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, settled, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

const word = officeGlobal("Word", {
  scalars: {
    name: "Heading 1",
    text: "Introduction",
    style: "Heading 1",
    title: "Report",
    _items: 6,
    _names: ["Heading 1", "Body Text", "Caption", "a", "b", "c"],
  },
});
globalThis.Word = word;
globalThis.__LLM_OFFICE_SKILLS__ = [{ name: "word-plain-english", description: "Say it plainly", hosts: ["word"] }];

const stub = await startStub({ chat: () => ({ frames: [textChunk("Noted.", { finish_reason: "stop" }), DONE] }) });

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: false },
  Office: {
    context: { host: "word", document: {}, requirements: { isSetSupported: () => true } },
    CoercionType: { text: "text", Text: "text" },
    onReady: (callback) => callback({ host: "word" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const composer = () => document.getElementById("input");

// ── the pane knows it is in Word

assert.equal(app().dataset.view, "chat");
await waitFor(() => /Word/.test(app().textContent), "the Word status line");
assert.match(app().textContent, /Ready in Word|Word · \d+|Enable edits/, "the pane knows it is in Word");

// ── the live selection is read from Word and shown as a pill

await waitFor(() => document.getElementById("selection-pill"), "the selection pill");
const pill = document.getElementById("selection-pill");
assert.ok(pill, "the pill is drawn once Word answers with a selection");
assert.match(textOf(pill), /word|Introduction|selected|“/i, `the pill describes the selection: ${textOf(pill)}`);

// Clicking the pill mutes it, and clicking again brings it back.
pill.click();
assert.equal(document.getElementById("selection-pill").classList.contains("off"), true, "muted");
document.getElementById("selection-pill").click();
assert.equal(document.getElementById("selection-pill").classList.contains("off"), false, "and back");

// ── a turn, with the pill's context riding along

typeInto(composer(), "what does this say?");
pressKey(composer(), "Enter");
await settled(document);
assert.match(app().textContent, /Noted\./, "the model answered");
const posted = stub.requests.filter((request) => request.method === "POST").at(-1);
assert.match(JSON.stringify(posted.body ?? {}), /what does this say\?/, "the question travelled");

// ── the Word-only affordances are the ones on screen

assert.equal(document.querySelectorAll(".msg").length >= 2, true, "question and answer");
assert.ok(document.getElementById("skills-btn"), "the skills palette is offered: Word has bundled skills");
assert.ok([...document.querySelectorAll(".tool-btn")].some((button) => button.textContent === "Selection"), "and the Selection button, which an Excel pane also has");
assert.match(textOf(document.getElementById("next-strip") ?? document.createElement("div")), /Audit document|Next/, "the quick prompts are Word's own");

// Focus refresh while Settings is open (no #selection-pill in DOM) is a safe no-op.
[...document.querySelectorAll("button")].find((b) => b.title === "Settings")?.click();
assert.equal(app().dataset.view, "settings");
globalThis.window.dispatchEvent(new Event("focus"));
await new Promise((r) => setTimeout(r, 20));

await stub.close();
// The pane keeps a ticker and a five-second yolo timer running, as a page does.
process.exit(0);
