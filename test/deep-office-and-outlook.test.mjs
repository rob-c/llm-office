// Tests for deepened Excel, Word, and PowerPoint verbs, custom user / slash skills,
// and full Outlook Email & Calendar draft-only integration.

import assert from "node:assert/strict";
import test from "node:test";
import { slashCommandsFor, suggestNextQueries } from "../src/core/next-query.js";
import { deleteCustomSkill, exportConfig, importConfig, upsertCustomSkill } from "../src/core/settings.js";
import { createExcelAdapter } from "../src/hosts/excel/index.js";
import { createOutlookAdapter } from "../src/hosts/outlook/index.js";
import { createPptAdapter } from "../src/hosts/powerpoint/index.js";
import { createWordAdapter } from "../src/hosts/word/index.js";

test("Excel deepened verbs: dependency_map, compare_ranges, clean_range, convert_to_values & set_sheet_visibility with undo", async () => {
  let writtenFormulas = null;
  let writtenValues = null;
  const sheets = {
    Summary: {
      name: "Summary",
      visibility: "Visible",
      load() {},
      getUsedRangeOrNullObject() {
        const u = {
          isNullObject: false,
          rowCount: 2,
          columnCount: 2,
          formulas: [["Metric", "Total"], ["Rev", "=SUM(Data!B2:B3)"]],
          load() {},
          getCell() { return { getResizedRange: () => u }; },
        };
        return u;
      },
      getRange(addr) {
        let _values = [["  Alice  ", "$1,250.50"], ["  bob", "25%"]];
        let _formulas = [["  Alice  ", "$1,250.50"], ["=A1", "25%"]];
        return {
          address: `Summary!${addr}`,
          rowIndex: 0,
          columnIndex: 0,
          rowCount: 2,
          columnCount: 2,
          get values() { return _values; },
          set values(v) { _values = v; writtenValues = v; },
          get formulas() { return _formulas; },
          set formulas(v) { _formulas = v; writtenFormulas = v; },
          load() {},
        };
      },
    },
    Data: {
      name: "Data",
      visibility: "Visible",
      load() {},
      getUsedRangeOrNullObject() {
        const u = {
          isNullObject: false,
          rowCount: 3,
          columnCount: 2,
          formulas: [["Item", "Amt"], ["A", 100], ["B", 200]],
          load() {},
          getCell() { return { getResizedRange: () => u }; },
        };
        return u;
      },
      getRange(addr) {
        return {
          address: `Data!${addr}`,
          rowIndex: 0,
          columnIndex: 0,
          rowCount: 2,
          columnCount: 2,
          values: [["  Alice  ", 1300], ["  bob", 0.25]],
          formulas: [["  Alice  ", 1300], ["  bob", 0.25]],
          load() {},
        };
      },
    },
    Orphan: {
      name: "Orphan",
      visibility: "Visible",
      load() {},
      getUsedRangeOrNullObject: () => ({ isNullObject: true, load() {} }),
    },
  };
  const Excel = {
    async run(fn) {
      return fn({
        workbook: {
          worksheets: {
            items: Object.values(sheets),
            load() {},
            getItem: (name) => sheets[name],
            getActiveWorksheet: () => sheets.Summary,
          },
        },
        async sync() {},
      });
    },
  };
  const adapter = createExcelAdapter({ Excel });

  // dependency_map detects Summary -> Data edge and Orphan sheet
  const dep = await adapter.execute({ verb: "excel.dependency_map", args: {} });
  assert.equal(dep.edges.length, 1);
  assert.equal(dep.edges[0].from, "Summary");
  assert.equal(dep.edges[0].to, "Data");
  assert.deepEqual(dep.orphan_sheets, ["Orphan"]);

  // clean_range trims text, coerces "$1,250.50" & "25%", applies title case, and preserves "=A1" formula
  const cleaned = await adapter.execute({
    verb: "excel.clean_range",
    args: { sheet: "Summary", address: "A1:B2", trim: true, coerce_numbers: true, text_case: "title" },
  });
  assert.equal(cleaned.numbers_coerced, 2);
  assert.equal(cleaned.formulas_preserved, 1);
  assert.deepEqual(writtenFormulas, [["Alice", 1250.5], ["=A1", 0.25]]);

  // convert_to_values captures original formulas for undo
  const freezeInv = await adapter.captureInverse({ verb: "excel.convert_to_values", args: { sheet: "Summary", address: "A1:B2" } });
  assert.equal(freezeInv.verb, "excel.write_formulas");
  const frozen = await adapter.execute({ verb: "excel.convert_to_values", args: { sheet: "Summary", address: "A1:B2" } });
  assert.equal(frozen.formulas_frozen, 1);
  assert.ok(Array.isArray(writtenValues));

  // set_sheet_visibility captures prior visibility for undo
  const visInv = await adapter.captureInverse({ verb: "excel.set_sheet_visibility", args: { sheet: "Orphan", visibility: "VeryHidden" } });
  assert.deepEqual(visInv, { verb: "excel.set_sheet_visibility", args: { sheet: "Orphan", visibility: "Visible" } });
  await adapter.execute({ verb: "excel.set_sheet_visibility", args: { sheet: "Orphan", visibility: "VeryHidden" } });
  assert.equal(sheets.Orphan.visibility, "VeryHidden");
});

test("Word deepened verbs: surgical redline diff, content controls + undo, read_section, properties, review_matrix", async () => {
  const surgicalOps = [];
  const paragraphs = [
    { text: "Executive Summary", style: "Heading 1", load() {} },
    {
      text: "The quarterly revenue increased rapidly this year.",
      style: "Normal",
      load() {},
      search(needle) {
        return {
          items: this.text.includes(needle)
            ? [{ insertText: (rep) => surgicalOps.push({ needle, rep }) }]
            : [],
          load() {},
        };
      },
      insertText(t) { this.text = t; },
    },
    { text: "Appendix", style: "Heading 1", load() {} },
    { text: "Extra notes.", style: "Normal", load() {} },
  ];
  const controls = [
    { id: 1, tag: "ClientName", title: "Client", text: "Old Corp", appearance: "BoundingBox", insertText(t) { this.text = t; } },
  ];
  const props = { title: "Draft Proposal", author: "Alice", subject: "", keywords: "", category: "", comments: "", load() {} };
  const Word = {
    async run(fn) {
      return fn({
        document: {
          properties: props,
          contentControls: { items: controls, load() {} },
          body: {
            paragraphs: { items: paragraphs, load() {} },
            getComments: () => ({ items: [{ id: "c1", authorName: "Bob", content: "Check figure", resolved: false }], load() {} }),
            getTrackedChanges: () => ({ items: [{ id: "t1", author: "Bob", type: "Inserted", text: "FY26" }], load() {} }),
          },
        },
        async sync() {},
      });
    },
  };
  const adapter = createWordAdapter({ Word });

  // Surgical redline diff replaces only the changed hunk instead of wiping the whole paragraph
  const redline = await adapter.execute({
    verb: "word.apply_redline_diff",
    args: { index: 1, new_text: "The quarterly revenue grew steadily this year." },
  });
  assert.equal(redline.surgical, true);
  assert.ok(surgicalOps.length >= 1);
  assert.match(surgicalOps.map((s) => s.rep).join(" "), /grew.*steadily/);

  // Content controls batch fill + undo capture
  const ccInv = await adapter.captureInverse({ verb: "word.fill_content_controls", args: { values: { ClientName: "Acme Ltd" } } });
  assert.deepEqual(ccInv, { verb: "word.fill_content_controls", args: { values: { ClientName: "Old Corp" } } });
  const filled = await adapter.execute({ verb: "word.fill_content_controls", args: { values: { ClientName: "Acme Ltd" } } });
  assert.equal(filled.updated_count, 1);
  assert.equal(controls[0].text, "Acme Ltd");

  // read_section returns Heading 1 + its body and stops before the next Heading 1
  const sec = await adapter.execute({ verb: "word.read_section", args: { heading: "executive" } });
  assert.equal(sec.start_index, 0);
  assert.equal(sec.end_index, 1);
  assert.equal(sec.paragraphs.length, 2);

  // properties undo & review_matrix
  const propInv = await adapter.captureInverse({ verb: "word.set_properties", args: { title: "Final Proposal" } });
  assert.deepEqual(propInv, { verb: "word.set_properties", args: { title: "Draft Proposal" } });
  const matrix = await adapter.execute({ verb: "word.review_matrix", args: {} });
  assert.equal(matrix.open_comments, 1);
  assert.equal(matrix.tracked_changes, 1);
});

test("PowerPoint deepened verbs: read_slide_geometry, composite card grid/process flow/timeline, match_size, rehearsal script", async () => {
  const shapes = [
    { id: "1", name: "Title 1", type: "Placeholder", left: 40, top: 20, width: 880, height: 60, textFrame: { textRange: { text: "Q4 Roadmap", font: {} } }, load() {} },
    { id: "2", name: "Box A", type: "GeometricShape", left: 40, top: 140, width: 200, height: 100, textFrame: { textRange: { text: "Phase 1", font: {} } }, load() {} },
    { id: "3", name: "Box B", type: "GeometricShape", left: 300, top: 140, width: 150, height: 80, textFrame: { textRange: { text: "Phase 2", font: {} } }, load() {} },
  ];
  let seq = 10;
  const makeCreated = (name, box = {}) => ({
    id: String(seq++),
    name,
    left: box.left ?? 0,
    top: box.top ?? 0,
    width: box.width ?? 100,
    height: box.height ?? 50,
    fill: { setSolidColor() {} },
    lineFormat: {},
    textFrame: { textRange: { text: "", font: {}, paragraphFormat: {} } },
    load() {},
  });
  const slide = {
    id: "sl-1",
    notesSlide: { body: { text: "Walk through Q4 milestones carefully." }, load() {} },
    shapes: {
      items: shapes,
      load() {},
      addGeometricShape(_type, box) {
        const s = makeCreated(`Shape ${seq}`, box);
        shapes.push(s);
        return s;
      },
      addTextBox(text, box) {
        const s = makeCreated(`Text ${seq}`, box);
        s.textFrame.textRange.text = text;
        shapes.push(s);
        return s;
      },
    },
    load() {},
  };
  const PowerPoint = {
    async run(fn) {
      return fn({ presentation: { slides: { items: [slide], load() {} } }, async sync() {} });
    },
  };
  const adapter = createPptAdapter({ PowerPoint });

  const geom = await adapter.execute({ verb: "ppt.read_slide_geometry", args: { index: 0 } });
  assert.equal(geom.shapes.length, 3);
  assert.ok(geom.suggested_content_box.top >= 96);

  await adapter.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Box A", "Box B"], dimension: "both", reference: "max" } });
  assert.equal(shapes[2].width, 200);
  assert.equal(shapes[2].height, 100);

  const cards = await adapter.execute({
    verb: "ppt.add_card_grid",
    args: { slide: 0, items: [{ title: "Speed", body: "2× faster" }, { title: "Trust", body: "Zero telemetry" }] },
  });
  assert.equal(cards.cards, 2);

  const flow = await adapter.execute({
    verb: "ppt.add_process_flow",
    args: { slide: 0, steps: [{ label: "Plan" }, { label: "Build" }, { label: "Ship" }] },
  });
  assert.equal(flow.steps, 3);

  const tl = await adapter.execute({
    verb: "ppt.add_timeline",
    args: { slide: 0, milestones: [{ date: "Jan", title: "Kickoff" }, { date: "Mar", title: "Launch" }] },
  });
  assert.equal(tl.milestones, 2);

  const script = await adapter.execute({ verb: "ppt.export_rehearsal_script", args: {} });
  assert.equal(script.slides, 1);
  assert.equal(script.script[0].title, "Q4 Roadmap");
  assert.ok(script.total_words >= 5);
});

test("Custom user / slash skills persist in settings, sync in exportConfig/importConfig, and surface in slashCommandsFor", () => {
  let s = upsertCustomSkill({ baseUrl: "http://127.0.0.1:11434/v1", model: "qwen2.5:14b" }, {
    command: "/Board-Brief",
    hosts: ["excel", "powerpoint"],
    prompt: "Format all numbers in £M and highlight >10% variances.",
  });
  assert.equal(s.customSkills.length, 1);
  assert.equal(s.customSkills[0].command, "board-brief");

  // Appears in Excel & PowerPoint slash commands, filtered out in Word
  const excelCmds = slashCommandsFor("excel", [], s.customSkills);
  assert.ok(excelCmds.some((c) => c.command === "/board-brief" && c.custom === true));
  const wordCmds = slashCommandsFor("word", [], s.customSkills);
  assert.equal(wordCmds.some((c) => c.command === "/board-brief"), false);

  // Round-trips cleanly through shared config export/import
  const roundTrip = importConfig(exportConfig(s, { includeSecrets: false }));
  assert.equal(roundTrip.customSkills.length, 1);
  assert.equal(roundTrip.customSkills[0].command, "board-brief");

  s = deleteCustomSkill(s, "board-brief");
  assert.equal(s.customSkills.length, 0);
});

test("Outlook Email & Calendar adapter: read, compose, draft_audit, reply/meeting drafts, undo, and external-pixel fence (zero send)", async () => {
  let currentSubject = "Q4 Budget Review";
  let currentBody = "Hi team, please see attached TODO figures.";
  const categories = ["Finance"];
  const openedReplies = [];
  const openedMeetings = [];

  const composeItem = {
    itemType: "message",
    itemId: "msg-123",
    subject: {
      getAsync: (cb) => cb({ status: "succeeded", value: currentSubject }),
      setAsync: (v, cb) => { currentSubject = v; cb({ status: "succeeded" }); },
    },
    body: {
      getAsync: (_type, cb) => cb({ status: "succeeded", value: currentBody }),
      setAsync: (v, _opts, cb) => { currentBody = v; cb({ status: "succeeded" }); },
      prependAsync: (v, _opts, cb) => { currentBody = `${v}\n${currentBody}`; cb({ status: "succeeded" }); },
      setSelectedDataAsync: (_v, _opts, cb) => cb({ status: "succeeded" }),
    },
    to: {
      getAsync: (cb) => cb({ status: "succeeded", value: [{ displayName: "Partner", emailAddress: "alex@external.org" }] }),
      addAsync: (_list, cb) => cb({ status: "succeeded" }),
    },
    cc: { getAsync: (cb) => cb({ status: "succeeded", value: [] }), addAsync: (_l, cb) => cb({ status: "succeeded" }) },
    attachments: [],
    categories: {
      getAsync: (cb) => cb({ status: "succeeded", value: [...categories] }),
      addAsync: (list, cb) => { categories.push(...list); cb({ status: "succeeded" }); },
      removeAsync: (list, cb) => {
        for (const x of list) { const i = categories.indexOf(x); if (i >= 0) categories.splice(i, 1); }
        cb({ status: "succeeded" });
      },
    },
    displayReplyForm: (opts) => openedReplies.push(opts),
  };

  const Office = {
    context: {
      mailbox: {
        userProfile: { emailAddress: "rob@internal.corp" },
        item: composeItem,
        displayNewAppointmentForm: (opts) => openedMeetings.push(opts),
      },
    },
  };

  const adapter = createOutlookAdapter({ Office });

  // draft_audit catches missing attachment, TODO placeholder, and external recipient
  const audit = await adapter.execute({ verb: "outlook.draft_audit", args: {} });
  assert.ok(audit.issues.some((i) => i.kind === "missing_attachment"));
  assert.ok(audit.issues.some((i) => i.kind === "placeholders"));
  assert.deepEqual(audit.external_recipients, ["alex@external.org"]);

  // set_subject & set_body capture inverses for undo
  const subInv = await adapter.captureInverse({ verb: "outlook.set_subject", args: { subject: "Updated Subject" } });
  assert.deepEqual(subInv, { verb: "outlook.set_subject", args: { subject: "Q4 Budget Review" } });
  await adapter.execute({ verb: "outlook.set_subject", args: { subject: "Updated Subject" } });
  assert.equal(currentSubject, "Updated Subject");

  // External tracking pixel (<img src="https://...">) is refused by external fence
  await assert.rejects(
    () => adapter.execute({ verb: "outlook.set_body", args: { body: '<img src="https://tracker.evil/px.gif">', html: true } }),
    /tracking pixel|external/i,
  );

  // Human-in-the-loop reply & meeting draft openers work cleanly without sending
  await adapter.execute({ verb: "outlook.open_reply_draft", args: { body: "Thanks, looks good!" } });
  assert.equal(openedReplies.length, 1);

  await adapter.execute({
    verb: "outlook.create_meeting_draft",
    args: { subject: "Budget Sync", start: "2026-12-06T10:00:00Z", end: "2026-12-06T10:30:00Z", required_attendees: ["alex@external.org"] },
  });
  assert.equal(openedMeetings.length, 1);
  assert.equal(openedMeetings[0].subject, "Budget Sync");

  // Outlook slash commands & next-query suggestions work
  const cmds = slashCommandsFor("outlook", [], []);
  assert.ok(cmds.some((c) => c.command === "/triage"));
  assert.ok(cmds.some((c) => c.command === "/polish-email"));
  const next = suggestNextQueries({ host: "outlook", actions: [{ name: "outlook.draft_audit", args: {} }], turnCount: 1 });
  assert.ok(next.length >= 2);
});
