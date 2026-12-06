// Scenario: a host without Office.context.sensitivityLabels.
//
// Draws no #label-chip, shows the quiet "Labels unavailable" status line, and does NOT block
// writes when unknownIsRestricted is off (the default).

import assert from "node:assert/strict";

import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, settled, startPane, textOf, typeInto } from "./harness.mjs";

const excel = officeGlobal("Excel", {
  scalars: {
    name: "Sheet1",
    address: "A1:B2",
    values: [["A", "B"], [1, 2]],
    rowCount: 2,
    columnCount: 2,
    _items: 1,
    _names: ["Sheet1"],
  },
});
globalThis.Excel = excel;

const stub = await startStub({
  chat: (body) => {
    const last = body.messages.at(-1);
    if (last?.role === "tool") {
      return { frames: [textChunk("Updated B2 to 99.", { finish_reason: "stop" }), DONE] };
    }
    return {
      frames: [
        toolChunk(0, {
          id: "u_w1",
          name: "excel.write_range",
          args: JSON.stringify({ sheet: "Sheet1", address: "B2", values: [[99]], why: "Update B2" }),
        }),
        textChunk("", { finish_reason: "tool_calls" }),
        DONE,
      ],
    };
  },
});

const page = openPage({
  settings: {
    baseUrl: stub.url,
    model: "stub-small",
    authKind: "bearer",
    apiKey: "sk-canary",
    toolsEnabled: true,
    allowWrites: true,
  },
  Office: {
    context: { host: "excel", document: {}, requirements: { isSetSupported: () => true } },
    onReady: (cb) => cb({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/taskpane.html` },
});
const { document } = page;
await startPane(document);

assert.equal(document.getElementById("label-chip"), null, "no label chip when API is absent");
assert.match(textOf(document.getElementById("label-status")), /Labels unavailable/i);

// Auto mode is NOT blocked when labels are unavailable and unknownIsRestricted is off.
document.querySelectorAll(".seg-btn").find((b) => b.textContent.startsWith("Auto")).click();
const writeCount = () => excel.calls.filter((c) => c.path.includes("values") && c.write).length;
typeInto(document.getElementById("input"), "Set B2 to 99");
pressKey(document.getElementById("input"), "Enter");
await settled(document);

assert.match(textOf(document.getElementById("app")), /Updated B2 to 99/);
assert.ok(writeCount() > 0, "write proceeded unblocked");

await stub.close();
process.exit(0);
