// Scenario: one-click "explain this selection" in Excel.
//
// Selects a range via the Excel double, verifies #explain-selection appears and is enabled,
// checks Alt-click fills the composer without sending, then clicks once to send a turn whose
// cited answer renders a button.cite[data-anchor] that navigates back into Excel.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, settled, startPane, textOf, waitFor } from "./harness.mjs";

const excel = officeGlobal("Excel", {
  scalars: {
    name: "Sales",
    address: "B2:B9",
    values: [[100], [120]],
    formulas: [["=SUM(A2:A9)"], [120]],
    rowCount: 2,
    columnCount: 1,
    _items: 1,
    _names: ["Sales"],
  },
});
globalThis.Excel = excel;

const stub = await startStub({
  chat: () => ({
    frames: [
      textChunk("The range [Sales!B2:B9] sums the inputs in column A.", { finish_reason: "stop" }),
      DONE,
    ],
  }),
});

const page = openPage({
  settings: {
    baseUrl: stub.url,
    model: "stub-small",
    authKind: "bearer",
    apiKey: "sk-canary",
    toolsEnabled: true,
    allowWrites: false,
  },
  Office: {
    context: { host: "excel", document: {}, requirements: { isSetSupported: () => true } },
    onReady: (cb) => cb({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/taskpane.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const explainBtn = () => document.getElementById("explain-selection");

await waitFor(() => explainBtn() && !explainBtn().hidden && !explainBtn().disabled, "enabled Explain button");

// Alt-click fills composer without sending a request.
explainBtn().dispatchEvent({ type: "click", altKey: true });
assert.match(document.getElementById("input").value, /\[Sales!B2:B9\]/);
assert.equal(stub.requests.length, 0, "Alt-click does not send");

// Single normal click sends one turn directly.
explainBtn().click();
await settled(document);
await waitFor(() => /sums the inputs/.test(textOf(app())), "explained answer");
assert.equal(stub.requests.filter((r) => r.method === "POST").length, 1);

// The selection body went inside <document_content>.
const sentBody = JSON.stringify(stub.requests.find((r) => r.method === "POST").body);
assert.match(sentBody, /<document_content>[\s\S]*ACTIVE SELECTION/);

// Cited anchor renders as button.cite[data-anchor] and clicking calls Excel navigation.
const cites = document.querySelectorAll("button.cite").filter((b) => b.getAttribute("data-anchor"));
assert.ok(cites.length >= 1, "at least one clickable citation");
const callsBefore = excel.calls.length;
cites[0].click();
await new Promise((r) => setTimeout(r, 40));
assert.ok(excel.calls.length > callsBefore, "clicking citation navigated via Excel adapter");

await stub.close();
process.exit(0);
