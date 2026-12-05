// Scenario: a visible plan before the first tool call (Review, Cancel, Edit, and Auto grace).
//
// Proves that in Review mode no write reaches the adapter before Run it is clicked, the plan
// steps render verbatim, Cancel abandons the turn, Edit the request refills the composer, and
// Auto mode runs after the 2-second cancel grace.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, settled, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

// Shorten only the 2000ms Auto plan grace timer so the test stays fast.
const realSetTimeout = globalThis.setTimeout;
globalThis.setTimeout = (fn, ms, ...rest) => realSetTimeout(fn, ms === 2000 ? 25 : ms, ...rest);

const excel = officeGlobal("Excel", {
  scalars: {
    name: "Sales",
    address: "A1:C3",
    values: [["Item", "Qty", "Total"], ["Pen", 2, 10]],
    rowCount: 2,
    columnCount: 3,
    _items: 1,
    _names: ["Sales"],
  },
});
globalThis.Excel = excel;

let turnCount = 0;
const stub = await startStub({
  chat: (body) => {
    const last = body.messages.at(-1);
    if (last?.role === "tool" && last.name === "meta.plan") {
      return {
        frames: [
          toolChunk(0, {
            id: `w_${turnCount}`,
            name: "excel.write_range",
            args: JSON.stringify({ sheet: "Sales", address: "C3", values: [[42]], why: "Write total" }),
          }),
          textChunk("", { finish_reason: "tool_calls" }),
          DONE,
        ],
      };
    }
    if (last?.role === "tool") {
      return { frames: [textChunk("Plan executed.", { finish_reason: "stop" }), DONE] };
    }
    turnCount += 1;
    const minimalPlan = turnCount === 2;
    return {
      frames: [
        toolChunk(0, {
          id: `p_${turnCount}`,
          name: "meta.plan",
          args: JSON.stringify(
            minimalPlan
              ? { steps: [{ what: "Update Sales!C3 once" }] }
              : {
                  steps: [
                    { what: "Read Sales!A1:C3 verbatim step", verb: "excel.read_range", where: "Sales!A1:C3", estimate: "read" },
                    { what: "Write total 42 into Sales!C3", verb: "excel.write_range", where: "Sales!C3", estimate: "1 cell" },
                  ],
                  assumptions: ["Header row is 1"],
                  risks: ["Overwrites C3"],
                },
          ),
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

const app = () => document.getElementById("app");
const seg = (label) => document.querySelectorAll(".seg-btn").find((b) => b.textContent.startsWith(label));

// 1. Review mode: draws #plan-card verbatim, zero writes before Run it.
seg("Review").click();
const writeCalls = () => excel.calls.filter((c) => c.path.includes("values") && c.write).length;

typeInto(document.getElementById("input"), "Add total to C3");
pressKey(document.getElementById("input"), "Enter");
await waitFor(() => document.getElementById("plan-card"), "plan card in Review mode");
const cardText = textOf(document.getElementById("plan-card"));
assert.match(cardText, /Read Sales!A1:C3 verbatim step/);
assert.match(cardText, /Header row is 1/);
assert.match(cardText, /Overwrites C3/);
assert.equal(writeCalls(), 0, "zero writes reached adapter before Run it");

// Click Run it → review card appears with the proposed write.
document.getElementById("plan-run-btn").click();
await settled(document);
await waitFor(() => document.getElementById("review-card"), "review card after Run it");

// 2. Cancel abandons the turn and leaves a transcript warning.
typeInto(document.getElementById("input"), "Update C3 again");
pressKey(document.getElementById("input"), "Enter");
await waitFor(() => document.getElementById("plan-cancel-btn"), "plan cancel button");
document.getElementById("plan-cancel-btn").click();
await settled(document);
assert.match(textOf(app()), /Plan cancelled/);

// 3. Edit the request cancels and restores the prompt into the composer.
typeInto(document.getElementById("input"), "Editable request prompt");
pressKey(document.getElementById("input"), "Enter");
await waitFor(() => document.getElementById("plan-edit-btn"), "plan edit button");
document.getElementById("plan-edit-btn").click();
await settled(document);
await waitFor(() => document.getElementById("input").value === "Editable request prompt", "composer refilled for editing");

// 3b. Clicking Stop while a plan card is waiting cancels the parked plan cleanly.
pressKey(document.getElementById("input"), "Enter");
await waitFor(() => document.getElementById("plan-card"), "plan card before stop");
document.getElementById("stop").click();
await settled(document);
assert.equal(document.getElementById("plan-card"), null, "stop cleared the parked plan");

// 4. Auto mode: writes arrive automatically after the grace period without pressing Run.
seg("Auto").click();
typeInto(document.getElementById("input"), "Auto write C3");
pressKey(document.getElementById("input"), "Enter");
await settled(document);
assert.match(textOf(app()), /Plan executed\./);
assert.ok(writeCalls() > 0, "Auto mode applied write after grace");

globalThis.setTimeout = realSetTimeout;
await stub.close();
process.exit(0);
