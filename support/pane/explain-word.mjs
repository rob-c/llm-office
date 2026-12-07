// Scenario: one-click "explain this selection" in Word (and disabled when selection is empty).

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, settled, startPane, textOf, waitFor } from "./harness.mjs";

let selectedText = "The supplier shall deliver within 30 days of invoice.";
const word = officeGlobal("Word", {
  scalars: {
    name: "Normal",
    style: "Normal",
    title: "Contract",
    get text() {
      return selectedText;
    },
    _items: 3,
    _names: ["Normal", "Heading 1", "Clause"],
  },
});
globalThis.Word = word;

const stub = await startStub({
  chat: () => ({
    frames: [
      textChunk("Paragraph [¶0] sets a 30-day delivery obligation.", { finish_reason: "stop" }),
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
    context: { host: "word", document: {}, requirements: { isSetSupported: () => true } },
    onReady: (cb) => cb({ host: "word" }),
  },
  location: { href: `${stub.origin}/llm-office/taskpane.html` },
});
const { document } = page;
await startPane(document);

const explainBtn = () => document.getElementById("explain-selection");
await waitFor(() => explainBtn() && !explainBtn().hidden && !explainBtn().disabled, "enabled Word Explain button");

explainBtn().click();
await settled(document);
await waitFor(() => /30-day delivery obligation/.test(textOf(document.getElementById("app"))), "Word answer");

const posted = JSON.stringify(stub.requests.find((r) => r.method === "POST").body);
assert.match(posted, /\[¶2\]/, "Word explain prompt names paragraph anchor ¶2");

const cites = document.querySelectorAll("button.cite").filter((b) => b.getAttribute("data-anchor"));
assert.ok(cites.length >= 1, "Word citation button rendered");
cites[0].click();

// When selection becomes empty, button becomes hidden & disabled.
selectedText = "   ";
document.getElementById("use-selection").click();
await waitFor(() => explainBtn().hidden && explainBtn().disabled, "Explain button hidden/disabled with no selection");

await stub.close();
process.exit(0);
