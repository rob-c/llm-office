// Scenario: a read-only turn offers no meta.plan tool and draws no plan card.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, settled, startPane, textOf, typeInto } from "./harness.mjs";

globalThis.Excel = officeGlobal("Excel", {
  scalars: { name: "Sheet1", address: "A1:B2", values: [[1, 2], [3, 4]], rowCount: 2, columnCount: 2, _items: 1, _names: ["Sheet1"] },
});

const stub = await startStub({
  chat: () => ({ frames: [textChunk("Read-only summary complete.", { finish_reason: "stop" }), DONE] }),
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

typeInto(document.getElementById("input"), "Summarise Sheet1");
pressKey(document.getElementById("input"), "Enter");
await settled(document);

assert.equal(document.getElementById("plan-card"), null, "no plan card drawn in Read mode");
assert.match(textOf(document.getElementById("app")), /Read-only summary complete\./);

const req = stub.requests.find((r) => r.method === "POST");
const offeredNames = (req.body.tools ?? []).map((t) => t.function.name);
assert.ok(!offeredNames.includes("meta.plan"), "meta.plan is not offered in Read mode");
const sys = req.body.messages.find((m) => m.role === "system")?.content ?? "";
assert.doesNotMatch(sys, /call meta\.plan/, "read-only system prompt does not ask for meta.plan");

await stub.close();
process.exit(0);
