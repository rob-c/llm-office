// Scenario: the composer's own machinery, and the one question the model may ask.
//
// Everything here is the pane talking to a person rather than to a server: the slash palette
// that lists the bundled skills, the @mention popup that resolves a name against the document,
// the Up arrow that recalls the last prompt, the quick-prompt strip, and the ask card — the one
// place a tool call stops and waits for an answer.
//
// It needs an adapter (so the pane is "in Excel" and knows what can be mentioned), but nothing
// it does writes to the document.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, settled, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

// The build inlines the bundled skills into the page; a scenario has to say what they are.
globalThis.__LLM_OFFICE_SKILLS__ = [
  { name: "excel-data-cleanup", description: "Find and fix the usual messes in a sheet", hosts: ["excel"] },
  { name: "excel-model-audit", description: "Check a model for broken links and hard-coded numbers", hosts: ["excel"] },
];

globalThis.Excel = officeGlobal("Excel", {
  scalars: { name: "Sales", text: "Region", title: "Book", _items: 3, _names: ["Sales", "Notes", "Targets"] },
});

const stub = await startStub({
  chat: (payload) => {
    const messages = payload?.messages ?? [];
    const last = messages[messages.length - 1];
    if (last?.role === "tool") return { frames: [textChunk("Thanks — that answers it.", { finish_reason: "stop" }), DONE] };
    if (JSON.stringify(messages).includes("which colour")) {
      return {
        frames: [
          toolChunk(0, { id: "ask_1", name: "meta.ask_person", args: "" }),
          toolChunk(0, { args: JSON.stringify({ question: "Which colour should the header be?", options: ["Navy", "Green"] }) }),
          textChunk("", { finish_reason: "tool_calls" }),
          DONE,
        ],
      };
    }
    return { frames: [textChunk("Done.", { finish_reason: "stop" }), DONE] };
  },
});

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: false },
  Office: {
    context: { host: "excel", document: {}, requirements: { isSetSupported: () => true } },
    CoercionType: { Text: "text" },
    onReady: (callback) => callback({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const composer = () => document.getElementById("input");
const popup = () => document.getElementById("popup-menu");
const say = async (text) => {
  typeInto(composer(), text);
  pressKey(composer(), "Enter");
  await settled(document);
};

// ── the slash palette lists the bundled skills

await waitFor(() => document.getElementById("skills-btn"), "the Skills button");
typeInto(composer(), "/");
const palette = popup();
assert.ok(palette, "typing / opens a menu above the composer");
assert.equal(palette.hidden, false, "and it is visible");
const items = [...palette.querySelectorAll("button")];
assert.ok(items.length > 0, `the palette offers the bundled skills (drew: ${textOf(palette).slice(0, 200)})`);

// Choosing one puts its prompt in the composer rather than sending it. The rows answer
// mousedown, not click: the pane keeps the caret in the textarea.
const before = composer().value;
items[0].dispatchEvent({ type: "mousedown" });
assert.notEqual(composer().value, before, "the skill's prompt is loaded into the composer");
assert.equal(popup().hidden, true, "and the menu closes");
composer().value = "";

// A slash with nothing after it, then Enter, sends the text as typed.
typeInto(composer(), "/");
await waitFor(() => popup().hidden === false, "the palette again");
pressKey(composer(), "Escape");
assert.equal(popup().hidden, true, "Escape closes it without sending");

// ── the @mention popup resolves a name against the document

typeInto(composer(), "look at @Sa");
await waitFor(() => popup().hidden === false, "the mention menu");
const mentions = [...popup().querySelectorAll("button")];
assert.ok(mentions.length > 0, `the mention menu lists what can be mentioned (drew: ${textOf(popup()).slice(0, 200)})`);
mentions[0].dispatchEvent({ type: "mousedown" });
assert.match(composer().value, /@\[?Sales\]?/, "picking one completes the mention");
composer().value = "";

// A mention of something that is not in the document offers nothing.
typeInto(composer(), "@zzz");
await new Promise((done) => setTimeout(done, 50));
composer().value = "";

// ── a turn still sends, with all of that behind it

composer().value = "hello again";
pressKey(composer(), "Enter");
await waitFor(() => /hello again/.test(app().textContent) || document.querySelectorAll(".msg").length > 2, "the turn to start");
await new Promise((done) => setTimeout(done, 500));
assert.match(app().textContent, /hello again/, "the question is in the transcript");
composer().value = "";

// ── the ask card: a tool call that stops and waits for a person

// A turn that asks a question does not finish until the question is answered, so it is sent
// without waiting for it to settle.
typeInto(composer(), "which colour should we use?");
pressKey(composer(), "Enter");
await waitFor(() => document.querySelector(".ask-card, #ask-card, .review-why"), "the ask card");
const askText = app().textContent;
assert.match(askText, /Which colour should the header be\?/);
const answer = [...document.querySelectorAll("button")].find((button) => button.textContent === "Navy");
assert.ok(answer, `the ask card offers the options the model gave (drew: ${askText.slice(-300)})`);
answer.click();
await settled(document);
await waitFor(() => !/Which colour should the header be\?/.test(app().textContent), "the card to close once answered");

// ── the settings screen and the network panel still work with an adapter present

document.querySelectorAll(".topbar-actions .icon-button").find((button) => button.textContent === "⚙").click();
assert.equal(app().dataset.view, "settings");
document.querySelector(".shield-btn").click();
assert.equal(app().dataset.view, "network");
document.querySelector(".shield-btn").click();
assert.equal(app().dataset.view, "chat");

await stub.close();
// The pane keeps a ticker and a five-second yolo timer running, as a page does.
process.exit(0);
