import assert from "node:assert/strict";
import test from "node:test";
import { explainChips, explainRequest } from "../src/core/explain-selection.js";

test("explainRequest returns null for missing, invalid, or empty selections across hosts", () => {
  assert.equal(explainRequest(), null);
  assert.equal(explainRequest({ host: "excel", selection: null }), null);
  assert.equal(explainRequest({ host: "excel", selection: "B2" }), null);
  assert.equal(explainRequest({ host: "excel", selection: { sheet: "Sales", address: "" } }), null);
  assert.equal(explainRequest({ host: "word", selection: { text: "   " } }), null);
  assert.equal(explainRequest({ host: "word", selection: {} }), null);
  assert.equal(explainRequest({ host: "powerpoint", selection: { slides: [] } }), null);
  assert.equal(explainRequest({ host: "powerpoint", selection: { slide: -1 } }), null);
  assert.equal(explainRequest({ host: "outlook", selection: { subject: "", text: "" } }), null);
  assert.equal(explainRequest({ host: "outlook", selection: {} }), null);
  assert.equal(explainRequest({ selection: { address: "A1" } }), null);
  assert.equal(explainRequest({ host: "unknown", selection: { address: "A1" } }), null);
});

test("explainRequest names host-specific anchors in citation format for all four hosts", () => {
  const xl = explainRequest({ host: "excel", selection: { sheet: "Sales", address: "B2:B9" } });
  assert.deepEqual(xl.anchors, ["Sales!B2:B9"]);
  assert.match(xl.prompt, /\[Sales!B2:B9\]/);
  assert.match(xl.title, /Sales!B2:B9/);

  const xlBare = explainRequest({ host: "excel", selection: { address: "C4" } });
  assert.deepEqual(xlBare.anchors, ["C4"]);
  assert.match(xlBare.prompt, /\[C4\]/);

  const wd = explainRequest({ host: "word", selection: { text: "The buyer shall indemnify...", paragraph: 14 } });
  assert.deepEqual(wd.anchors, ["¶14"]);
  assert.match(wd.prompt, /\[¶14\]/);

  const wdNoPara = explainRequest({ host: "word", selection: { text: "Some text" } });
  assert.deepEqual(wdNoPara.anchors, ["selection"]);
  assert.match(wdNoPara.prompt, /selected passage/);

  const ppt = explainRequest({ host: "ppt", selection: { slides: [2], shapes: [{ name: "Chart 1" }] } });
  assert.deepEqual(ppt.anchors, ["slide 3"]);
  assert.match(ppt.prompt, /\[slide 3\]/);
  assert.match(ppt.prompt, /1 selected shape\)/);

  const pptMulti = explainRequest({ host: "powerpoint", selection: { slide: 0, shapes: [{}, {}] } });
  assert.deepEqual(pptMulti.anchors, ["slide 1"]);
  assert.match(pptMulti.prompt, /2 selected shapes\)/);

  const pptNoShapes = explainRequest({ host: "powerpoint", selection: { slide: 1 } });
  assert.deepEqual(pptNoShapes.anchors, ["slide 2"]);
  assert.doesNotMatch(pptNoShapes.prompt, /focusing on/);

  const mail = explainRequest({ host: "outlook", selection: { subject: "Q3 Budget Sign-off", body: "Please confirm by Friday." } });
  assert.deepEqual(mail.anchors, ["Q3 Budget Sign-off"]);
  assert.match(mail.prompt, /Q3 Budget Sign-off/);

  const mailNoSubject = explainRequest({ host: "outlook", selection: { text: "Can you review?" } });
  assert.deepEqual(mailNoSubject.anchors, ["this message"]);
  assert.match(mailNoSubject.prompt, /this email/);
});

test("explainChips never offers more than three chips and adapts to formulas and hosts", () => {
  assert.deepEqual(explainChips(), []);
  assert.deepEqual(explainChips({ host: "excel", selection: {} }), []);

  const formulaChips = explainChips({
    host: "excel",
    selection: { sheet: "Model", address: "F10", formula: "=SUM(B10:E10)" },
  });
  assert.equal(formulaChips.length, 3);
  assert.match(formulaChips[0].label, /formula/i);
  assert.match(formulaChips[0].prompt, /\[Model!F10\]/);

  const factFormulaChips = explainChips({
    host: "excel",
    selection: { sheet: "Model", address: "F10" },
    facts: { selection: { formula: "=A1*2" } },
  });
  assert.equal(factFormulaChips[0].id, "trace-formula");

  const rangeChips = explainChips({ host: "excel", selection: { sheet: "Sales", address: "A1:C5" }, facts: null });
  assert.equal(rangeChips.length, 3);
  assert.equal(rangeChips[0].id, "explain-range");

  const wordChips = explainChips({ host: "word", selection: { text: "Clause 4", paragraph: 3 } });
  assert.equal(wordChips.length, 3);
  assert.match(wordChips[1].prompt, /\[¶3\]/);

  const pptChips = explainChips({ host: "powerpoint", selection: { slide: 4 } });
  assert.equal(pptChips.length, 3);
  assert.match(pptChips[1].prompt, /\[slide 5\]/);

  const mailChips = explainChips({ host: "outlook", selection: { subject: "Update" } });
  assert.equal(mailChips.length, 3);
  assert.equal(mailChips[0].id, "asks");
});
