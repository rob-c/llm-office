import assert from "node:assert/strict";
import test from "node:test";
import { dominates, profileFromFacts, styleProfileClause } from "../src/core/style-profile.js";

test("empty or single-occurrence facts produce an empty profile and empty clause", () => {
  assert.deepEqual(profileFromFacts(), {});
  assert.deepEqual(profileFromFacts({ host: "excel", formats: [["General", "", "$#,##0.00"]] }), {});
  assert.deepEqual(profileFromFacts({ host: "excel", formats: "$#,##0.00" }), {});
  assert.equal(dominates({}), false);
  assert.equal(dominates(null), false);
  assert.equal(styleProfileClause(null), "");
  assert.equal(styleProfileClause({}), "");
});

test("60% majority number format dominates and is stated as the format", () => {
  const profile = profileFromFacts({
    host: "excel",
    formats: [
      ["#,##0.00 [$£-809]", "#,##0.00 [$£-809]", "#,##0.00 [$£-809]"],
      ["#,##0.00 [$£-809]", "dd/mm/yyyy", "General"],
    ],
    tableStyles: [{ name: "TableStyleMedium2", count: 2 }],
  });
  assert.equal(profile.numberFormats.length, 1);
  assert.equal(profile.numberFormats[0].sample, "#,##0.00 [$£-809]");
  assert.equal(dominates(profile), true);

  const clause = styleProfileClause(profile);
  assert.match(clause, /^CONVENTIONS IN THIS DOCUMENT/);
  assert.match(clause, /#,##0\.00 \[\$£-809\]/);
  assert.match(clause, /80%/);
  assert.match(clause, /TableStyleMedium2/);
});

test("mixed number formats below 60% list the top two with counts", () => {
  const profile = profileFromFacts({
    host: "excel",
    formats: [
      { sample: "dd/mm/yyyy", count: 3 },
      { sample: "$#,##0.00", count: 3 },
      { format: "0.0%", count: 2 },
      { name: "0.00", count: 0 },
    ],
  });
  assert.equal(dominates(profile), false);
  const clause = styleProfileClause(profile);
  assert.match(clause, /mixed/i);
  assert.match(clause, /\$#,##0\.00/);
  assert.match(clause, /dd\/mm\/yyyy/);
});

test("Word selection style overrides document majority when they differ", () => {
  const profile = profileFromFacts({
    host: "word",
    styles: [
      { name: "Normal", count: 20 },
      { name: "Heading 2", count: 4 },
      { name: "Quote", count: 1 },
    ],
    selectionStyle: "Heading 2",
  });
  const clause = styleProfileClause(profile);
  assert.match(clause, /Paragraph style at selection: "Heading 2"/);
  assert.match(clause, /document majority is "Normal"/);

  const same = profileFromFacts({
    host: "word",
    styles: ["Normal", "Normal", "Normal"],
    selectionStyle: "Normal",
  });
  assert.match(styleProfileClause(same), /Paragraph style at selection: "Normal"\./);

  const docOnly = profileFromFacts({
    host: "word",
    styles: ["Normal", "Normal", "Heading 1", "Heading 1"],
  });
  assert.match(styleProfileClause(docOnly), /Document styles in use: "Heading 1" \(2\), "Normal" \(2\)/);
});

test("PowerPoint theme palette, fonts, and limit cap are rendered cleanly", () => {
  const p1 = profileFromFacts({
    host: "ppt",
    theme: {
      master: "Corporate Dark",
      colours: { accent1: "#1B5E20", accent2: "#0078D4", empty: "" },
      fonts: { heading: "Segoe UI Semibold", body: "Segoe UI", blank: "" },
    },
  });
  assert.equal(p1.host, "powerpoint");
  const clause = styleProfileClause(p1, { limit: 2 });
  assert.equal(clause.split("\n").length, 3); // header + 2 lines
  assert.match(clause, /Corporate Dark/);
  assert.match(clause, /#1B5E20/);

  const p2 = profileFromFacts({
    host: "powerpoint",
    theme: { palette: ["#112233", null, ""] },
  });
  assert.match(styleProfileClause(p2), /#112233/);

  const p3 = profileFromFacts({
    host: "powerpoint",
    theme: { name: "Clean", colors: { a: "#445566", b: null }, fonts: { body: "Arial", blank: null } },
  });
  assert.match(styleProfileClause(p3), /#445566/);

  const selOnly = profileFromFacts({ host: "word", selectionStyle: "Quote" });
  assert.match(styleProfileClause(selOnly), /Paragraph style at selection: "Quote"\./);

  assert.deepEqual(profileFromFacts({ host: "excel", formats: [null, { sample: null }], theme: {} }), {});
  assert.deepEqual(profileFromFacts({ host: "excel", formats: 42, theme: { name: "", palette: 123, fonts: {} } }), {});
  assert.equal(styleProfileClause({ numberFormats: [], styles: [], tableStyles: [] }), "");
  assert.equal(styleProfileClause({ theme: { name: null, palette: null, fonts: null } }), "");
  assert.match(styleProfileClause(p1, { limit: 6 }), /Theme fonts:/);
});
