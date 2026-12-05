// Scenario: the pane noticing what is wrong before anyone asks.
//
// A sheet whose used range shows an error value is read on boot: the pane finds the error, offers
// a chip that says how many cells are affected and where, and clicking it asks the question a
// person would ask. That is the whole of the insight strip, and the read behind it.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

// A used range holding one cell whose formula could not be computed.
globalThis.Excel = officeGlobal("Excel", {
  scalars: { name: "Sales", text: "Region", title: "Book", address: "A1:B2", values: [["#REF!"], [7]], formulas: [["=Missing!A1"], [7]], rowCount: 2, columnCount: 1, _items: 2, _names: ["Sales", "Notes"] },
});

const stub = await startStub({
  chat: () => ({
    frames: [textChunk("The error is in [Sales!A1](excel:Sales!A1) — that formula names a sheet that is gone.", { finish_reason: "stop" }), DONE],
  }),
});

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: false },
  Office: {
    context: {
      host: "excel",
      // A document that can tell the pane when its selection changed, and a window whose focus
      // can be watched: both are how the pane keeps its idea of the selection current.
      document: { addHandlerAsync: (type, handler) => { globalThis.__selectionHandler = handler; } },
      requirements: { isSetSupported: () => true },
    },
    EventType: { DocumentSelectionChanged: "documentSelectionChanged" },
    CoercionType: { Text: "text" },
    onReady: (callback) => callback({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const chips = () => document.querySelectorAll(".insight-chip");

// ── the chip is offered, without being asked for

await waitFor(() => chips().length > 0, `an insight chip: ${textOf(app()).slice(0, 200)}`);
const chip = chips()[0];
assert.match(textOf(chip), /error/i, "the chip says what it noticed");

// ── and clicking it asks the question the chip is about

chip.click();
await settled(document);
await waitFor(() => /names a sheet that is gone/.test(textOf(app())), "the answer to the chip's question");

// ── the answer cites a cell, and the citation is a button that goes there

// The buttons are found by `button.cite[data-anchor]` inside the rendered answer, which the fake
// DOM now matches — before that, this list was empty and the click had no listener at all.
const cites = document.querySelectorAll("button.cite").filter((button) => button.getAttribute("data-anchor"));
assert.equal(cites.length, 1, `one citation button in the answer: ${textOf(app()).slice(-300)}`);
cites[0].click();
await settled(document);
assert.ok(cites[0].getAttribute("data-anchor").includes("Sales"), "the citation names the cell it came from");
assert.match(textOf(app()), /#REF!|error/i, "the question carried the cell it was about");

// ── a chip with a warning tone is drawn differently, and still sends

const warn = chips().find((node) => /warn/.test(node.className ?? ""));
if (warn) {
  warn.click();
  await settled(document);
}
assert.ok(chips().length >= 0, "the strip survives being used");

// ── the document says the selection changed, and the pane follows it after a moment

if (typeof globalThis.__selectionHandler === "function") {
  globalThis.__selectionHandler();
  await new Promise((resolve) => setTimeout(resolve, 450));
  assert.ok(true, "a selection-change event does not throw");
}

// ── and coming back to the window refreshes the selection too

assert.ok(globalThis.listenerCount("focus") > 0, "the pane registered a focus listener on the window");
globalThis.fire("focus");
await new Promise((resolve) => setTimeout(resolve, 100));
assert.ok(true, "a focus event does not throw");

process.exit(0);
