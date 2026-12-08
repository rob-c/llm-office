// The Word side of the pane's document bridge.
//
// Word's API is batched like Excel's, but what it returns is prose: the whole body as text, a
// count of paragraphs, a count of tables. Reading is capped because a 90-page report is not a
// prompt, and inserting a table has to say where it went.

import assert from "node:assert/strict";
import test from "node:test";
import { createOfficeHost } from "../src/ui/office-host.js";

const LONG = "word ".repeat(3000); // 15 000 characters, over the read cap

/** A Word global whose run() hands a fake document to the body. */
function fakeWord({ text = "A short memo.\nSecond paragraph.", paragraphs = 2, tables = 1 } = {}) {
  const inserted = [];
  const body = {
    text,
    load() {},
    paragraphs: { items: Array.from({ length: paragraphs }, () => ({})), load() {} },
    tables: { items: Array.from({ length: tables }, () => ({})), load() {} },
    insertTable(rows, cols, location, values) {
      inserted.push({ where: "body", rows, cols, location, values });
    },
  };
  const selection = {
    insertTable(rows, cols, location, values) {
      inserted.push({ where: "selection", rows, cols, location, values });
    },
  };
  const Word = {
    run: async (fn) => fn({ document: { body, getSelection: () => selection }, sync: async () => {} }),
  };
  return { Word, inserted };
}

const hostFor = (options) => {
  const { Word, inserted } = fakeWord(options);
  return { host: createOfficeHost({ context: { host: "Word" } }, { Excel: null, Word }), inserted };
};

// ─────────────────────────────────────────────────────── reading

test("a document reads back as its text, with counts of what it holds", async () => {
  const { host } = hostFor({ text: "One.\nTwo.", paragraphs: 2, tables: 3 });
  assert.deepEqual(await host.wordReadDocument(), { text: "One.\nTwo.", truncated: false, paragraphCount: 2, tableCount: 3 });
});

test("a long document is cut, and says that it was cut", async () => {
  const { host } = hostFor({ text: LONG });
  const read = await host.wordReadDocument();
  assert.equal(read.truncated, true);
  assert.match(read.text, /…\(truncated\)$/);
});

test("the cut is at a character budget, not at a paragraph boundary", async () => {
  const { host } = hostFor({ text: LONG });
  const read = await host.wordReadDocument();
  assert.equal(read.text.replace("\n…(truncated)", "").length, 8000);
});

test("an empty document is empty text and no tables, not an error", async () => {
  const { host } = hostFor({ text: "", paragraphs: 0, tables: 0 });
  assert.deepEqual(await host.wordReadDocument(), { text: "", truncated: false, paragraphCount: 0, tableCount: 0 });
});

// ─────────────────────────────────────────────────────── inserting a table

test("a table at the end of the document goes on the body", async () => {
  const { host, inserted } = hostFor();
  const result = await host.wordInsertTable({ rows: [["a", "b"]], location: "End" });
  assert.deepEqual(result, { ok: true, rows: 1, cols: 2, location: "End" });
  assert.equal(inserted[0].where, "body");
  assert.equal(inserted[0].location, "End");
});

test("a table at the start of the document goes on the body too", async () => {
  const { host, inserted } = hostFor();
  await host.wordInsertTable({ rows: [["a"]], location: "Start" });
  assert.equal(inserted[0].where, "body");
});

test("a table anywhere else inserts after the selection, which is where the person is looking", async () => {
  const { host, inserted } = hostFor();
  await host.wordInsertTable({ rows: [["a"]], location: "Selection" });
  assert.equal(inserted[0].where, "selection");
  assert.equal(inserted[0].location, "After");
});

test("with no location named, the selection is used", async () => {
  const { host, inserted } = hostFor();
  await host.wordInsertTable({ rows: [["a"]] });
  assert.equal(inserted[0].where, "selection");
});

test("the cells go to Word as strings, because a table cell holds text", async () => {
  const { host, inserted } = hostFor();
  await host.wordInsertTable({ rows: [[1, 2.5], [true, null]] });
  assert.deepEqual(inserted[0].values, [["1", "2.5"], ["true", ""]]);
});

test("a ragged table is padded, so Word gets a rectangle", async () => {
  const { host, inserted } = hostFor();
  await host.wordInsertTable({ rows: [["a", "b"], ["c"]] });
  assert.deepEqual(inserted[0].values, [["a", "b"], ["c", ""]]);
});

test("the size reported is the size inserted, not the size asked for", async () => {
  const { host } = hostFor();
  assert.deepEqual(await host.wordInsertTable({ rows: [["a", "b", "c"], ["d"]] }), {
    ok: true,
    rows: 2,
    cols: 3,
    location: "Selection",
  });
});

test("a table with nothing in it is refused rather than inserted empty", async () => {
  const { host } = hostFor();
  await assert.rejects(() => host.wordInsertTable({ rows: [] }), /non-empty 2D array/);
});

// ─────────────────────────────────────────────────────── the host's own view

test("the Word host reports itself as Word, and nothing else", async () => {
  const { host } = hostFor();
  const caps = { kind: host.kind, available: host.available };
  assert.equal(caps.kind, "word");
  assert.equal(caps.available, true);
});

test("the Excel verbs are still callable on a Word pane and refuse by name", async () => {
  const { host } = hostFor();
  await assert.rejects(() => host.excelReadRange({ range: "A1" }), /Excel host API is not available/);
});
