// Scenario: follow the document's own conventions in Word.
//
// The selection paragraph's style ("Heading 2") is named in the system prompt's conventions
// clause so edits keep writing in the same style.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, settled, startPane, typeInto } from "./harness.mjs";

const word = officeGlobal("Word", {
  scalars: {
    name: "Normal",
    nameLocal: "Normal",
    style: "Heading 2",
    text: "2. Scope of Work",
    title: "Proposal",
    _items: 4,
    _names: ["Normal", "Normal", "Heading 1", "Heading 2"],
  },
});
globalThis.Word = word;

const stub = await startStub({
  chat: () => ({ frames: [textChunk("Drafted in Heading 2.", { finish_reason: "stop" }), DONE] }),
});

const page = openPage({
  settings: {
    baseUrl: stub.url,
    model: "stub-small",
    authKind: "bearer",
    apiKey: "sk-canary",
    toolsEnabled: true,
    allowWrites: false,
    followConventions: true,
  },
  Office: {
    context: { host: "word", document: {}, requirements: { isSetSupported: () => true } },
    onReady: (cb) => cb({ host: "word" }),
  },
  location: { href: `${stub.origin}/llm-office/taskpane.html` },
});
const { document } = page;
await startPane(document);

const input = document.getElementById("input");
typeInto(input, "Add the next subheading");
pressKey(input, "Enter");
await settled(document);

const posted = stub.requests.filter((r) => r.method === "POST").at(-1);
const sys = posted.body.messages.find((m) => m.role === "system")?.content ?? "";
assert.match(sys, /CONVENTIONS IN THIS DOCUMENT/);
assert.match(sys, /Paragraph style at selection: "Heading 2"/);

await stub.close();
process.exit(0);
