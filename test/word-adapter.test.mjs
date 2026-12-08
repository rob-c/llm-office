// The Word adapter's verbs, driven through a fake document.
//
// Word is where a model is most likely to be helpful and most likely to be wrong: paragraphs are
// numbered, styles are inherited, and a "small edit" can restyle a section. What the adapter
// returns is what the model reasons from, so the counts and anchors matter.

import assert from "node:assert/strict";
import test from "node:test";
import { CODES } from "../src/core/errors.js";
import { createWordAdapter } from "../src/hosts/word/index.js";
import { fakeWord } from "../support/fake-hosts.mjs";

const adapter = () => {
  const made = fakeWord();
  return { word: createWordAdapter({ Word: made.Word }), ...made };
};
const run = (word, verb, args = {}) => word.execute({ verb, args });

// ─────────────────────────────────────────────────────── what the document is

test("the snapshot is an outline with the heading it found, not the text of the document", async () => {
  const { word } = adapter();
  const snapshot = await run(word, "word.snapshot");
  assert.equal(snapshot.paragraphs, 3);
  assert.equal(snapshot.outline[0].style, "Heading 1");
  assert.equal(snapshot.outline[0].index, 0);
});

test("the document's statistics are the numbers a person would quote", async () => {
  const { word } = adapter();
  const stats = await run(word, "word.read_document_stats");
  assert.equal(stats.paragraphs, 3);
  assert.ok(stats.words > 0);
  assert.equal(stats.headings, 1);
  assert.equal(stats.tables, 1);
});

test("a paragraph window is a window, with a total beside it", async () => {
  const { word } = adapter();
  const read = await run(word, "word.read_paragraphs", { start: 0, count: 5 });
  assert.equal(read.total, 3);
  assert.ok(Array.isArray(read.paragraphs));
});

test("the tables are read with their values, which is the only way to see a table", async () => {
  const { word } = adapter();
  const read = await run(word, "word.read_tables");
  assert.equal(read.tables[0].rows, 2);
  assert.equal(read.tables[0].cols, 2);
  assert.deepEqual(read.tables[0].values, [["a", "b"], ["c", "d"]]);
});

test("the fields are listed with their codes, so a model knows what will update", async () => {
  const { word } = adapter();
  assert.equal((await run(word, "word.read_fields")).fields[0].code, "PAGE");
});

test("the OOXML of the body can be read, and says how much of it there is", async () => {
  const { word } = adapter();
  const read = await run(word, "word.get_ooxml", { target: "body" });
  assert.equal(read.target, "body");
  assert.ok(read.length > 0);
});

// ─────────────────────────────────────────────────────── comments

test("the comments are listed with whether each is resolved", async () => {
  const { word } = adapter();
  const listed = await run(word, "word.list_comments");
  assert.equal(listed.comments[0].id, "c1");
  assert.equal(listed.comments[0].resolved, false);
});

test("a comment can be resolved, and the result says what it was before", async () => {
  const { word } = adapter();
  const resolved = await run(word, "word.resolve_comment", { comment_id: "c1" });
  assert.equal(resolved.comment_id, "c1");
  assert.equal(resolved.resolved, true);
  assert.equal(resolved.before, false);
});

test("a comment can be replied to; whether that resolves it is the caller's to say", async () => {
  const { word } = adapter();
  const replied = await run(word, "word.reply_comment", { comment_id: "c1", text: "Done." });
  assert.equal(replied.replied, true);
  assert.equal(replied.resolved, false, "a reply alone does not resolve the thread");
  const andResolve = await run(word, "word.reply_comment", { comment_id: "c1", text: "Done.", resolve: true });
  assert.equal(andResolve.replied, true);
});

test("a comment can be deleted", async () => {
  const { word } = adapter();
  assert.deepEqual(await run(word, "word.delete_comment", { comment_id: "c1" }), { deleted: true, comment_id: "c1" });
});

// ─────────────────────────────────────────────────────── edits

test("replacing the selection reports both sides, so the card can show a diff", async () => {
  const { word } = adapter();
  const replaced = await run(word, "word.replace_selection", { text: "hello" });
  assert.equal(replaced.before, "selected text");
  assert.equal(replaced.after, "hello");
  assert.equal(replaced.anchor, null);
});

test("a search and replace reports how many places it changed", async () => {
  const { word } = adapter();
  const replaced = await run(word, "word.search_replace", { query: "memo", replace: "note" });
  assert.equal(replaced.replaced, 1);
  assert.equal(replaced.query, "memo");
  assert.equal(replaced.replacement, "note");
});

test("a style can be applied to the selection", async () => {
  const { word } = adapter();
  assert.deepEqual(await run(word, "word.apply_style", { style: "Heading 1" }), { style: "Heading 1", target: "selection" });
});

test("a page break is a page break, not an empty paragraph", async () => {
  const { word } = adapter();
  assert.deepEqual(await run(word, "word.insert_page_break", {}), { page_break: true });
});

test("a heading level outside 1..6 is refused with the range it wants", async () => {
  const { word } = adapter();
  await assert.rejects(() => run(word, "word.insert_heading", { text: "x", level: 0 }), /heading level must be an integer 1\.\.6, got 0/);
});

test("a colour that is not one is refused before the style is touched", async () => {
  const { word } = adapter();
  await assert.rejects(() => run(word, "word.set_style_format", { style: "Heading 1", color: "blue" }), /color must be a colour like #1B5E20/);
});

// ─────────────────────────────────────────────────────── what this build cannot do

const UNSUPPORTED = [
  ["word.capture_page", {}, /no way to render a page as an image/],
  ["word.list_tracked_changes", {}, /needs WordApi 1\.6/],
  ["word.accept_tracked_changes", {}, /needs WordApi 1\.6/],
  ["word.reject_tracked_changes", {}, /needs WordApi 1\.6/],
  ["word.add_footnote", { text: "x" }, /footnotes require WordApi 1\.5/],
];
for (const [verb, args, pattern] of UNSUPPORTED) {
  test(`${verb} says which Word version it needs instead of failing silently`, async () => {
    const { word } = adapter();
    await assert.rejects(() => run(word, verb, args), (err) => {
      assert.equal(err.code, CODES.UNSUPPORTED);
      assert.match(err.message, pattern);
      return true;
    });
  });
}

test("a verb that does not exist is refused as unsupported, by name", async () => {
  const { word } = adapter();
  await assert.rejects(() => run(word, "word.teleport", {}), /word\.teleport is not implemented for Word in this build/);
});

// ─────────────────────────────────────────────────────── the door

test("a write that would make Word fetch something is refused before anything happens", async () => {
  const { word } = adapter();
  await assert.rejects(
    () => run(word, "word.insert_ooxml", { ooxml: '<Relationship TargetMode="External"/>' }),
    /Word will not be asked to fetch anything from outside this file/,
  );
});

test("reading is never fenced, so a document that mentions a field code can still be read", async () => {
  const { word } = adapter();
  await assert.doesNotReject(() => run(word, "word.read_paragraphs", { start: 0, count: 3 }));
});

test("every mutating verb moves the version once, and a read does not", async () => {
  const { word } = adapter();
  const before = word.version();
  await run(word, "word.insert_page_break", {});
  assert.equal(word.version(), before + 1);
  await run(word, "word.read_document_stats", {});
  assert.equal(word.version(), before + 1);
});

test("the adapter reports itself as Word, with the requirement it needs", async () => {
  const { word } = adapter();
  const caps = await word.capabilities();
  assert.equal(word.kind, "word");
  assert.equal(caps.kind, "word");
  assert.ok(caps.requirements);
});

test("the adapter's facts are what the drift detector compares", async () => {
  const { word } = adapter();
  const facts = await word.facts();
  assert.equal(typeof facts.paragraphs, "number");
});

// ─────────────────────────────────────────────────────── where text landed

test("inserting at the end adds a paragraph and says where it went", async () => {
  const { word } = adapter();
  const inserted = await run(word, "word.insert_text", { text: "hello", location: "end" });
  assert.equal(inserted.as, "paragraph", "a new paragraph, not text run into the last one");
  assert.equal(typeof inserted.paragraph, "number");
});

test("inserting at the start is its own case, and says so in words", async () => {
  const { word } = adapter();
  const inserted = await run(word, "word.insert_text", { text: "hello", location: "start" });
  assert.equal(inserted.where, "at the start of the document");
});

test("appending paragraphs reports how many, and where the first landed", async () => {
  const { word } = adapter();
  const appended = await run(word, "word.append_paragraphs", { paragraphs: ["one", "two"] });
  assert.equal(appended.appended, 2);
  assert.equal(typeof appended.paragraph, "number");
});

test("replacing a paragraph keeps its style and reports both sides", async () => {
  const { word } = adapter();
  const replaced = await run(word, "word.replace_paragraph", { index: 1, text: "new" });
  assert.equal(replaced.before.text, "Paragraph 2.");
  assert.equal(replaced.before.style, "Normal");
  assert.match(replaced.anchor, /^word:¶1#/);
});

test("replacing a paragraph that is not there is out of bounds, with the index", async () => {
  const { word } = adapter();
  await assert.rejects(() => run(word, "word.replace_paragraph", { index: 99, text: "x" }), (err) => {
    assert.equal(err.code, CODES.BOUNDS);
    assert.match(err.message, /there is no paragraph 99/);
    return true;
  });
});

test("a table is inserted with its size, and says where it landed", async () => {
  const { word } = adapter();
  const table = await run(word, "word.insert_table", { rows: 2, cols: 2, cells: [["a", "b"], ["c", "d"]] });
  assert.equal(table.rows, 2);
  assert.equal(table.cols, 2);
  assert.equal(typeof table.paragraph, "number");
});

test("F8: word.insert_table refuses 0x0 and out-of-range dimensions", async () => {
  const { word } = adapter();
  await assert.rejects(() => run(word, "word.insert_table", { rows: 0, cols: 0 }), /rows must be an integer between 1 and 100/);
  await assert.rejects(() => run(word, "word.insert_table", { rows: 2, cols: 0 }), /cols must be an integer between 1 and 20/);
  await assert.rejects(() => run(word, "word.insert_table", { rows: 2, cols: 25 }), /cols must be an integer between 1 and 20/);
});

test("a heading says which heading it is, by name", async () => {
  const { word } = adapter();
  assert.deepEqual(await run(word, "word.insert_heading", { text: "Head", level: 2 }), {
    ok: true,
    heading: "Heading 2",
    text: "Head",
    paragraph: 3,
    where: "at paragraph 4",
  });
});
