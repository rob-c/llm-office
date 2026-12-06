// The curated Office.js reference the model can consult.
//
// The point is not completeness: it is that the model reads a real signature instead of
// inventing an API. So the tests are about the search behaving sensibly — an exact name beats a
// substring, a host narrows rather than confuses, a task word still finds something — and about
// the answer being readable as three lines the model can act on.

import assert from "node:assert/strict";
import test from "node:test";
import { fetchApiIndex, formatMatches, loadApiIndex, searchApi } from "../src/core/apiIndex.js";

const names = (query, opts) => searchApi(query, opts).matches.map((m) => m.name);

// ─────────────────────────────────────────────────────── the data itself

test("the index loads from the repository and has entries", () => {
  const index = loadApiIndex();
  assert.ok(Array.isArray(index.entries));
  assert.ok(index.entries.length > 10);
});

test("every entry carries what the model needs to use it", () => {
  for (const entry of loadApiIndex().entries) {
    for (const field of ["host", "name", "signature", "note", "since"]) {
      assert.equal(typeof entry[field], "string", `${entry.name}.${field}`);
      assert.ok(entry[field].length > 0, `${entry.name}.${field}`);
    }
  }
});

test("the same index is handed back rather than re-read every call", () => {
  assert.equal(loadApiIndex(), loadApiIndex());
});

test("the fetch path short-circuits to the file when Node is available", async () => {
  const index = await fetchApiIndex(undefined, { platform: { getBuiltinModule: process.getBuiltinModule } });
  assert.ok(index.entries.length > 10);
});

// ─────────────────────────────────────────────────────── searching

test("an exact API name is the strongest match and comes first", () => {
  assert.equal(names("Range.rowHidden")[0], "Range.rowHidden");
});

test("a partial name still finds the family", () => {
  assert.ok(names("range").length > 1);
});

test("matching ignores case", () => {
  assert.deepEqual(names("RANGE.ROWHIDDEN"), names("range.rowhidden"));
});

test("a task word finds the API that does that job", () => {
  assert.ok(names("hide rows").includes("Range.rowHidden"));
});

test("camelCase identifiers find matching APIs and curated Word hyperlink uses Range.hyperlink", () => {
  assert.ok(names("contentControls", { host: "Word" }).includes("Document.contentControls"));
  assert.ok(names("slideNotes", { host: "PowerPoint" }).includes("Slide.notesSlide"));
  assert.ok(names("hyperlink", { host: "Word" }).includes("Range.hyperlink"));
  assert.ok(!loadApiIndex().entries.some((e) => e.name === "Range.insertHyperlink"));
});

test("a host narrows the answer rather than adding to it", () => {
  const excel = names("range", { host: "Excel" });
  const word = names("range", { host: "Word" });
  assert.ok(excel.length > 0);
  for (const name of word) {
    const entry = loadApiIndex().entries.find((e) => e.name === name);
    assert.equal(entry.host, "Word");
  }
});

test("the host can be given in any case", () => {
  assert.deepEqual(names("range", { host: "excel" }), names("range", { host: "Excel" }));
});

test("a limit caps the answer, because a tool result has a budget", () => {
  assert.equal(searchApi("cell", { limit: 2 }).matches.length, 2);
  assert.equal(searchApi("cell").matches.length <= 5, true);
});

test("an empty query asks for something to search on, rather than listing everything", () => {
  const result = searchApi("");
  assert.deepEqual(result.matches, []);
  assert.match(result.note, /give an API name, a host, or a task word/);
});

test("a query that matches nothing is an empty answer, not an error", () => {
  assert.deepEqual(searchApi("zzzzqqq").matches, []);
});

test("the query is echoed back, so a result can be traced to the question", () => {
  assert.equal(searchApi("range").query, "range");
});

test("searching can be done against an injected index, for a test or another host", () => {
  const index = {
    entries: [
      { host: "Excel", name: "Alpha.one", signature: "alpha.one()", note: "the first", since: "1.0" },
      { host: "Word", name: "Beta.two", signature: "beta.two()", note: "the second", since: "1.0" },
    ],
  };
  assert.deepEqual(names("alpha", { index }), ["Alpha.one"]);
});

// ─────────────────────────────────────────────────────── reading an answer

test("a match is three lines: where it is, its signature, and what it does", () => {
  const text = formatMatches(searchApi("Range.rowHidden", { limit: 1 }));
  const [first, second, third] = text.split("\n");
  assert.match(first, /^Excel · Range\.rowHidden \(\d/);
  assert.equal(second, "  range.rowHidden = true");
  assert.match(third, /^ {2}Hides the whole rows/);
});

test("several matches are separated, one block each", () => {
  const text = formatMatches(searchApi("range", { limit: 2 }));
  assert.equal(text.split("\n").filter((line) => /·/.test(line)).length, 2);
});

test("no match says so with the query in it", () => {
  assert.equal(formatMatches(searchApi("zzzzqqq")), "No API matched “zzzzqqq”.");
});

test("no match repeats the hint when there was one", () => {
  assert.match(formatMatches(searchApi("")), /No API matched “”\. give an API name/);
});

// ─────────────────────────────────────────────────────── the pane's path
//
// Last in the file on purpose: it fills the module's one-entry cache with a small index.

test("in a browser the index is fetched once, and the answer is reused", async () => {
  let fetches = 0;
  const fetchImpl = async () => {
    fetches += 1;
    return new Response(JSON.stringify({ note: "fetched", entries: [{ host: "Excel", name: "A.b", signature: "a.b()", note: "n", since: "1.0" }] }));
  };
  const first = await fetchApiIndex("https://pages.example/llm-office/references/officejs.json", { fetchImpl, platform: null, reset: true });
  const second = await fetchApiIndex("https://pages.example/llm-office/references/officejs.json", { fetchImpl, platform: null });
  assert.equal(first.entries[0].name, "A.b");
  assert.equal(second, first, "the same object, not a second fetch");
  assert.equal(fetches, 1);
});
