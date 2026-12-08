// Scenario: sensitivity labels exposed by Office.context.sensitivityLabels.
//
// Shows #label-chip with the document's label ("Highly Confidential"), blocks automatic writes
// in Auto mode and explains why on the Review card, then allows applying once switched to
// Review mode and unlocked with DELETE.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { choose, openPage, pressKey, setChecked, settled, startPane, submit, textOf, typeInto, waitFor } from "./harness.mjs";

const excel = officeGlobal("Excel", {
  scalars: {
    name: "Finance",
    address: "A1:B2",
    values: [["Metric", "Value"], ["EBITDA", 500]],
    rowCount: 2,
    columnCount: 2,
    _items: 1,
    _names: ["Finance"],
  },
});
globalThis.Excel = excel;

const stub = await startStub({
  chat: (body) => {
    const last = body.messages.at(-1);
    if (last?.role === "tool") {
      return { frames: [textChunk("Proposed the update for your review.", { finish_reason: "stop" }), DONE] };
    }
    return {
      frames: [
        toolChunk(0, {
          id: "lbl_w1",
          name: "excel.write_range",
          args: JSON.stringify({ sheet: "Finance", address: "B2", values: [[550]], why: "Update EBITDA" }),
        }),
        textChunk("", { finish_reason: "tool_calls" }),
        DONE,
      ],
    };
  },
});

let activeLabel = { id: "hc-1", name: "Highly Confidential", tooltip: "Board restricted" };
const page = openPage({
  settings: {
    baseUrl: stub.url,
    model: "stub-small",
    authKind: "bearer",
    apiKey: "sk-canary",
    toolsEnabled: true,
    allowWrites: true,
    labelPolicy: { threshold: "confidential", unknownIsRestricted: false },
  },
  Office: {
    context: {
      host: "excel",
      document: {},
      requirements: { isSetSupported: () => true },
      sensitivityLabels: {
        getAsync(cb) {
          cb({ status: "succeeded", value: activeLabel });
        },
      },
    },
    onReady: (cb) => cb({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/taskpane.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const seg = (label) => document.querySelectorAll(".seg-btn").find((b) => b.textContent.startsWith(label));

// 1. Title bar shows #label-chip with the document's label name.
const chip = document.getElementById("label-chip");
assert.ok(chip, "#label-chip rendered");
assert.equal(chip.textContent, "Highly Confidential");
assert.equal(document.getElementById("label-status"), null, "unavailable status hidden when labels are available");

// 2. Auto & Append modes are disabled in mode bar on Highly Confidential document;
//    if a user was already in Auto mode when the label took effect, writes are still held in Review card.
assert.equal(seg("Auto").disabled, true, "Auto mode disabled on Highly Confidential document");
assert.equal(seg("Append").disabled, true, "Append mode disabled on Highly Confidential document");
seg("Auto").disabled = false;
seg("Auto").click();
const writeCount = () => excel.calls.filter((c) => c.path.includes("values") && c.write).length;
typeInto(document.getElementById("input"), "Set B2 to 550");
pressKey(document.getElementById("input"), "Enter");
await settled(document);

assert.equal(writeCount(), 0, "Auto mode write was NOT auto-applied on Highly Confidential document");
assert.ok(document.getElementById("review-card"), "write was queued in review card");
assert.ok(document.getElementById("label-policy-banner"), "review card explains label restriction");
assert.equal(document.getElementById("apply-all-btn").disabled, true, "Apply all disabled in Auto mode");
assert.match(document.getElementById("apply-all-btn").title, /Highly Confidential/);

// Even if applyPending is invoked directly while in Auto mode, the policy guard refuses it.
const applyBtn = document.getElementById("apply-all-btn");
applyBtn.disabled = false;
applyBtn.click();
await waitFor(() => /blocks automatic edits in yolo mode/.test(textOf(app())), "applyPending guard warning");
assert.equal(writeCount(), 0, "applyPending guard blocked write in Auto mode");

// 3. Switch to Review mode, type DELETE, and Apply succeeds.
seg("Review").click();
const deleteInput = document.querySelector("#review-card .confirm-delete input");
assert.ok(deleteInput, "DELETE gate shown for restricted labelled document");
typeInto(deleteInput, "DELETE");
assert.equal(document.getElementById("apply-all-btn").disabled, false, "unlocked after typing DELETE in Review mode");
// Switch the host label to an unrestricted Public label (no tooltip) so post-apply refreshDocumentHints updates it.
activeLabel = { id: "pub-1", name: "Public", tooltip: "" };
document.getElementById("apply-all-btn").click();
await waitFor(() => /Applied 1 change/.test(textOf(app())), "change applied after Review + DELETE");
assert.ok(writeCount() > 0, "write reached Excel after Review + DELETE");

// 4. Settings exposes threshold & unknownIsRestricted controls and persists them; Public label chip renders unrestricted.
const gear = document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙");
gear.click();
await waitFor(() => app().dataset.view === "settings", "settings view");
choose(document.getElementById("field-labelThreshold"), "internal");
setChecked(document.getElementById("field-unknownIsRestricted"), true);
submit(document.querySelector("form"));
await waitFor(() => app().dataset.view === "chat", "saved back to chat");
await waitFor(() => document.getElementById("label-chip")?.textContent === "Public", "unrestricted Public chip");
assert.equal(document.getElementById("label-chip").classList.contains("restricted"), false);
assert.match(document.getElementById("label-chip").title, /Sensitivity label: Public/);

await stub.close();
process.exit(0);
