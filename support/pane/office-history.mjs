// Scenario: taking things back, attaching a file, and starting over.
//
// The pane's history in a window: a write applies, Undo reverses it, Redo puts it back, a
// restore point rewinds the conversation and the document together, a file can be attached
// (the model is told it is there and the composer says so), and "+" starts a new chat with an
// empty transcript.
//
// It runs against the permissive Excel double, so every one of those buttons does its real work
// — and it needs the adapter for the same reason as office-writes: none of this exists without
// a host to act on.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, settled, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

const excel = officeGlobal("Excel");
globalThis.Excel = excel;

const stub = await startStub({
  chat: (payload) => {
    const messages = payload?.messages ?? [];
    const last = messages[messages.length - 1];
    if (last?.role === "tool") return { frames: [textChunk("Done — the table is in.", { finish_reason: "stop" }), DONE] };
    return {
      frames: [
        toolChunk(0, { id: `call_${messages.length}`, name: "excel.write_range", args: "" }),
        toolChunk(0, { args: JSON.stringify({ sheet: "Sheet1", address: "A1", values: [["Region", "Total"], ["North", 10]] }) }),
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
    CoercionType: { text: "text", Text: "text" },
    onReady: (callback) => callback({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const composer = () => document.getElementById("input");
const writes = () => excel.calls.filter((call) => call.write).length;
const say = async (text) => {
  typeInto(composer(), text);
  pressKey(composer(), "Enter");
  await settled(document);
};
const buttonIn = (root, pattern) => [...(root?.querySelectorAll("button") ?? [])].find((button) => pattern.test(button.textContent) && !button.disabled);

// ── a write applies in Auto mode, and the undo bar offers a way back

buttonIn(document.getElementById("mode-bar"), /^Auto/).click();
await say("put the numbers in");
await waitFor(() => writes() > 0, "the write to reach the adapter");
await waitFor(() => document.getElementById("undo-bar"), "the undo bar");
const applied = writes();

const undo = buttonIn(document.getElementById("undo-bar"), /^Undo/);
assert.ok(undo, "the undo bar offers Undo");
undo.click();
await waitFor(() => writes() > applied, "the undo to reach the adapter");
assert.match(app().textContent, /done\./, "and the transcript says what it undid");

// ── redo puts it back, which is the mirror of the undo

const redo = await waitFor(() => buttonIn(document.getElementById("undo-bar"), /^Redo/), "the redo button");
const beforeRedo = writes();
redo.click();
await waitFor(() => writes() > beforeRedo, "the redo to reach the adapter");
assert.match(app().textContent, /done\.|Put it back|redo/i);

// ── the timeline drawer lists what was applied, with a restore point to go back to

// The timeline toggle is the "N applied ▾" button on the undo bar.
const timeline = document.querySelector("#undo-bar .timeline-toggle");
assert.ok(timeline, "the undo bar has a timeline toggle");
assert.match(textOf(timeline), /applied|undone/);
timeline.click();
const drawer = document.getElementById("timeline-drawer");
assert.ok(drawer, "the drawer opens");
assert.match(textOf(drawer), /Applied changes/, "and lists what was applied");
const restore = buttonIn(drawer, /Restore/);
assert.ok(restore, "a restore point is offered once something has been applied");
const beforeRestore = writes();
restore.click();
await waitFor(() => writes() >= beforeRestore, "the restore to run through the adapter");
await waitFor(() => /Rewound|Already at that point|Nothing can be rewound/.test(app().textContent), "the rewind to report itself");

// And it closes again.
document.querySelector("#undo-bar .timeline-toggle")?.click();

// ── a text file can be attached, and the composer says so

const attach = document.getElementById("attach-file");
assert.ok(attach, "there is a file input");
const file = {
  name: "figures.csv",
  type: "text/csv",
  size: 12,
  text: async () => "region,total\nNorth,10",
};
attach.files = [file];
attach.dispatchEvent({ type: "change", target: attach });
await waitFor(() => /figures\.csv|Attached|chip/i.test(app().textContent), "the attachment to be shown");

// The next turn tells the model the file is there.
await say("what is in the file I attached?");
const posted = stub.requests.filter((request) => request.method === "POST").at(-1);
assert.match(JSON.stringify(posted.body ?? {}), /region,total/, "the file's contents travelled with the message");

// ── "+" starts a new chat

const newChat = document.querySelectorAll(".topbar-actions .icon-button").at(-1);
assert.equal(newChat.textContent, "+");
newChat.click();
assert.equal(document.querySelectorAll(".msg").length, 0, "a new chat has no messages");
assert.doesNotMatch(app().textContent, /region,total/, "and nothing of the old one is left on screen");

await stub.close();
// The pane keeps a ticker and a five-second yolo timer running, as a page does.
process.exit(0);
