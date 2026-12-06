// Scenario: a pane in Excel that is allowed to write, with a model that asks it to.
//
// This is the safety stack in the window a person actually sees. In the default (Auto) mode a
// write applies at once and the undo bar appears with an Undo that really reverts it through the
// adapter; switched to Review, the same write waits in a review card with Apply and Discard. It
// runs against the permissive Office double (support/fake-office-run.mjs), so every one of those
// buttons does its real work — and it is the only scenario that reaches the pane's review, diff,
// undo and restore code at all, because none of it exists until an adapter is present.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, settled, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

const excel = officeGlobal("Excel");
globalThis.Excel = excel;

/** One writing tool call per turn, then an answer — the shape a model actually produces. */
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
    CoercionType: { Text: "text" },
    onReady: (callback) => callback({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const composer = () => document.getElementById("input");
/** Every assignment the adapter made on a workbook object: the record of a write. The double keeps
 *  its own book of which sheets have been touched (`__trackSheet`); that is the fake counting, not
 *  the adapter writing, so it is not a write. */
const writes = () => excel.calls.filter((call) => call.write && !call.path.includes("__trackSheet")).length;
const mode = (label) => {
  const found = [...document.querySelectorAll("#mode-bar button, .mode-bar button")].find((button) => button.textContent.startsWith(label));
  assert.ok(found, `there is no ${label} mode button`);
  return found;
};
const buttonSaying = (saying) => {
  const found = document.querySelectorAll("button").find((button) => button.textContent === saying);
  assert.ok(found, `there is no button saying ${JSON.stringify(saying)} — the pane drew: ${app().textContent.slice(0, 400)}`);
  return found;
};
const say = async (text) => {
  typeInto(composer(), text);
  pressKey(composer(), "Enter");
  await settled(document);
};

// ── the pane knows it is in Excel

assert.equal(app().dataset.view, "chat");
assert.match(textOf(document.getElementById("model-pill")), /stub-small/);
await waitFor(() => document.querySelectorAll(".tool-btn").length > 0, "the document tool buttons");
assert.match(app().textContent, /Excel · \d+/, "the tools badge names the host and how many verbs it has");

// ── Auto mode (explicitly selected): the write applies, and the undo bar offers a way back

mode("Auto").click();
const before = writes();
await say("put the numbers in");
await waitFor(() => writes() > before, "the change to reach the adapter");
assert.equal(document.querySelectorAll(".review-item").length, 0, "in Auto mode nothing waits for review");
const undoBar = document.getElementById("undo-bar");
assert.ok(undoBar, "the undo bar is drawn once something has been applied");
assert.match(textOf(undoBar), /1 applied/);
const applied = writes();
buttonSaying("Undo").click();
await waitFor(() => writes() > applied, "the undo to reach the adapter");
assert.doesNotMatch(textOf(document.getElementById("undo-bar") ?? document.createElement("div")), /1 applied/, "and the entry is marked reverted");

// ── Review: the same write waits, and can be applied by hand

mode("Review").click();
const beforeReview = writes();
await say("put it in again");
await waitFor(() => document.querySelectorAll(".review-item").length > 0, "the review card");
await new Promise((done) => setTimeout(done, 200));
assert.equal(writes(), beforeReview, "a change waiting for review has not touched the document");
assert.match(textOf(document.querySelector(".review-item")), /Region|Write|Sheet1/, "the card says what it would do");
const applyAll = document.getElementById("apply-all-btn");
assert.ok(applyAll, "with one button to apply");
applyAll.click();
await waitFor(() => document.querySelectorAll(".review-item").length === 0, "the card to go once applied");
assert.ok(writes() > beforeReview, "applying ran it through the adapter");

// ── Review: a change can also be discarded, and the document is left alone

mode("Review").click();
const beforeDiscard = writes();
await say("put it in a third time");
await waitFor(() => document.querySelectorAll(".review-item").length > 0, "the second review card");
const beforeDiscardCheck = writes();
buttonSaying("Discard").click();
await waitFor(() => document.querySelectorAll(".review-item").length === 0, "the card to go once discarded");
assert.equal(writes(), beforeDiscardCheck, "a discarded change never reached the document");

// ── Read: the tools are offered but a write is refused, and the refusal is shown

mode("Read").click();
const beforeRead = writes();
await say("try to write while reading");
await new Promise((done) => setTimeout(done, 300));
assert.equal(writes(), beforeRead, "nothing was written in read-only mode");
assert.equal(document.querySelectorAll(".review-item").length, 0, "and nothing was queued for review either");

await stub.close();
// The pane keeps a ticker and a five-second yolo timer running, as a page does.
process.exit(0);
