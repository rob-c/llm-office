// Scenario: follow the document's own conventions in Excel.
//
// Reads the open sheet's number formats into a style profile once per document version,
// injects the concrete format string into the system prompt when the switch is on,
// and omits it when the switch is turned off in Settings.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, setChecked, settled, startPane, submit, typeInto, waitFor } from "./harness.mjs";

const excel = officeGlobal("Excel", {
  scalars: {
    name: "Budget",
    address: "B2:C4",
    values: [[100, 200], [300, 400]],
    numberFormat: [
      ["#,##0.00 [$£-809]", "#,##0.00 [$£-809]"],
      ["#,##0.00 [$£-809]", "#,##0.00 [$£-809]"],
    ],
    rowCount: 2,
    columnCount: 2,
    _items: 1,
    _names: ["Budget"],
  },
});
let emptySelection = false;
const origRun = excel.run;
excel.run = (fn) =>
  origRun((ctx) => {
    if (!emptySelection) return fn(ctx);
    const wrapped = new Proxy(ctx, {
      get(target, prop) {
        if (prop === "workbook") {
          return new Proxy(target.workbook, {
            get(wb, p) {
              if (p === "getSelectedRange") {
                return () => ({ load() {}, address: "A:A", rowCount: 1048576, columnCount: 1 });
              }
              if (p === "worksheets") {
                return new Proxy(wb.worksheets, {
                  get(wsCol, wp) {
                    if (wp === "getActiveWorksheet") {
                      return () => ({
                        load() {},
                        name: "Budget",
                        getUsedRangeOrNullObject: () => ({ load() {}, isNullObject: true }),
                        getRange: (...a) => wb.worksheets.getActiveWorksheet().getRange(...a),
                      });
                    }
                    return wsCol[wp];
                  },
                });
              }
              return wb[p];
            },
          });
        }
        return target[prop];
      },
    });
    return fn(wrapped);
  });
globalThis.Excel = excel;

const stub = await startStub({
  chat: () => ({ frames: [textChunk("Formatted to match.", { finish_reason: "stop" }), DONE] }),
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
    context: { host: "excel", document: {}, requirements: { isSetSupported: () => true } },
    onReady: (cb) => cb({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/taskpane.html` },
});
const { document } = page;
await startPane(document);

const sendPrompt = async (text) => {
  const input = document.getElementById("input");
  typeInto(input, text);
  pressKey(input, "Enter");
  await settled(document);
};

// Turn 1: switch is ON → system prompt carries the workbook's GBP number format.
await sendPrompt("Add a subtotal row");
const posts = () => stub.requests.filter((r) => r.method === "POST");
const sys1 = posts()[0].body.messages.find((m) => m.role === "system")?.content ?? "";
assert.match(sys1, /CONVENTIONS IN THIS DOCUMENT/);
assert.match(sys1, /#,##0\.00 \[\$£-809\]/);

// Turn 2 on same document version: style profile is cached (no extra read_format call).
const formatLoadsBefore = excel.calls.filter((c) => c.path.includes("numberFormat") || JSON.stringify(c.args).includes("numberFormat")).length;
await sendPrompt("And add a variance column");
const formatLoadsAfter = excel.calls.filter((c) => c.path.includes("numberFormat") || JSON.stringify(c.args).includes("numberFormat")).length;
assert.equal(formatLoadsAfter, formatLoadsBefore, "style profile cached for unchanged document version");

// Turn the switch OFF in Settings → next turn omits conventions.
const gear = document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙");
gear.click();
await waitFor(() => document.getElementById("app").dataset.view === "settings", "settings view");
setChecked(document.getElementById("field-followConventions"), false);
submit(document.querySelector("form"));
await waitFor(() => document.getElementById("app").dataset.view === "chat", "back to chat");

await sendPrompt("Summarise column B");
const sys3 = posts().at(-1).body.messages.find((m) => m.role === "system")?.content ?? "";
assert.doesNotMatch(sys3, /CONVENTIONS IN THIS DOCUMENT/);
assert.doesNotMatch(sys3, /#,##0\.00 \[\$£-809\]/);

// Turn switch back ON with empty selection to exercise default address fallback ("A1:F20").
gear.click();
await waitFor(() => document.getElementById("app").dataset.view === "settings", "settings view again");
setChecked(document.getElementById("field-followConventions"), true);
submit(document.querySelector("form"));
await waitFor(() => document.getElementById("app").dataset.view === "chat", "chat again");
emptySelection = true;
document.getElementById("use-selection").click();
await waitFor(() => document.getElementById("selection-pill").hidden, "empty selection");
await sendPrompt("Check formatting without selection");
assert.match(posts().at(-1).body.messages.find((m) => m.role === "system")?.content ?? "", /CONVENTIONS IN THIS DOCUMENT/);

await stub.close();
process.exit(0);
