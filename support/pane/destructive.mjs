// Scenario: a change that cannot be taken back.
//
// The model proposes clearing a range, which is destructive and has no inverse. The pane does not
// offer Apply for it: it asks the person to type DELETE first, keeps Apply disabled until the word
// is there, and only then runs it. This drives the gate, the unlock, and the apply.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

globalThis.Excel = officeGlobal("Excel", {
  scalars: { name: "Sales", text: "Region", title: "Book", address: "A1:B2", values: [["a"], ["b"]], rowCount: 2, columnCount: 1, _items: 2, _names: ["Sales", "Notes"] },
});

const stub = await startStub({
  chat: (payload) => {
    const messages = payload?.messages ?? [];
    const last = messages[messages.length - 1];
    if (last?.role === "tool") return { frames: [textChunk("Cleared.", { finish_reason: "stop" }), DONE] };
    return {
      frames: [
        toolChunk(0, { id: "c1", name: "excel.clear_range", args: JSON.stringify({ sheet: "Sales", address: "A1:B2" }) }),
        textChunk("", { finish_reason: "tool_calls" }),
        DONE,
      ],
    };
  },
});

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: true },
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
const card = () => document.getElementById("review-card");
const applyAll = () => document.getElementById("apply-all-btn");
const composer = () => document.getElementById("input");
const say = (text) => {
  typeInto(composer(), text);
  composer().dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
};

say("clear the table");
await settled(document);
await waitFor(() => card(), `a review card: ${textOf(app()).slice(0, 300)}`);
assert.ok(card(), "the pending change is shown before it is applied");
assert.match(textOf(card()), /DELETE/, "a destructive change asks for the word DELETE");
assert.equal(applyAll().disabled, true, "and Apply is refused until it is typed");

// ── the wrong word does not unlock it

const gate = document.querySelectorAll("input").find((node) => String(node.placeholder ?? "") === "DELETE");
assert.ok(gate, "there is a box to type DELETE into");
typeInto(gate, "delete please");
await waitFor(() => applyAll().disabled === true, "a near miss to leave Apply disabled");

// ── the word itself unlocks it, and Apply runs

typeInto(gate, "DELETE");
await waitFor(() => applyAll().disabled === false, "the exact word to unlock Apply");
applyAll().click();
await settled(document);
await waitFor(() => /Cleared\./.test(textOf(app())) || !card(), "the change to be applied and the turn to finish");
assert.match(textOf(app()), /Cleared\.|cleared|Applied/i, "the pane says what happened");

process.exit(0);
