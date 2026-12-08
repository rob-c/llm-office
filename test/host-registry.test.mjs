// Which host is open, what this build of Office can run, and the two pieces of plumbing
// between the pane and whatever Office is underneath.
//
// Three small modules that share one job: turn "I am in some Office app" into a decision.
// `hosts/registry.js` decides which adapter to build, `ui/office-host.js` turns a matrix or a
// pasted block of text into cells, and `scripts/manifest.mjs` decides the one address the
// manifest is allowed to name.

import assert from "node:assert/strict";
import test from "node:test";
import {
  MANIFEST_FILE,
  PAGES_PLACEHOLDER,
  defaultPagesUrl,
  manifestId,
  manifestSource,
  normalisePagesUrl,
  outlookManifestSource,
  pagesUrlFromRemote,
  renderManifest,
} from "../scripts/manifest.mjs";
import { HOSTS, createAdapterFor, detectHost, gateVerbs, hostLabel } from "../src/hosts/registry.js";
import {
  formatMatrixAsTsv,
  normalizeMatrix,
  parseTextForExcel,
  splitSheetRange,
} from "../src/ui/office-host.js";

// ─────────────────────────────────────────────────────── which host is open

test("the host Office reports is recognised, whatever its case", () => {
  assert.equal(detectHost({ context: { host: "Excel" } }), "excel");
  assert.equal(detectHost({ context: { host: "Word" } }), "word");
  assert.equal(detectHost({ context: { host: "PowerPoint" } }), "powerpoint");
  assert.equal(detectHost({ context: { host: "Outlook" } }), "outlook");
});

test("a mailbox host is Outlook, because that is the name it uses on the web", () => {
  assert.equal(detectHost({ context: { host: "Mailbox" } }), "outlook");
});

test("the host Office.onReady() reported wins over the global", () => {
  assert.equal(detectHost({ context: { host: "Excel" } }, { host: "Word" }), "word");
});

test("with no host name, the presence of the host's own API identifies it", () => {
  const before = globalThis.Excel;
  globalThis.Excel = { run() {} };
  try {
    assert.equal(detectHost({}), "excel");
  } finally {
    if (before === undefined) delete globalThis.Excel;
    else globalThis.Excel = before;
  }
});

test("a document with a mailbox but no host name is Outlook", () => {
  assert.equal(detectHost({ context: { mailbox: {} } }), "outlook");
});

test("not in Office at all is null, rather than a guess", () => {
  assert.equal(detectHost({}), null);
  assert.equal(detectHost(null), null);
});

test("every host the registry knows has a kind, a label and an adapter", () => {
  for (const [key, entry] of Object.entries(HOSTS)) {
    assert.equal(entry.kind, key);
    assert.ok(entry.label.length > 0);
    assert.match(entry.adapter, /^\.\.\/.+\.js$/);
  }
});

test("a host's label is its own name, and an unknown host is echoed back", () => {
  assert.equal(hostLabel("excel"), "Excel");
  assert.equal(hostLabel("powerpoint"), "PowerPoint");
  assert.equal(hostLabel("visio"), "visio");
});

// ─────────────────────────────────────────────────────── requirement sets

test("a verb with no requirement is always supported", () => {
  const { supported, unsupportedReasons } = gateVerbs({ "excel.read_range": { host: "excel" } }, { isSetSupported: () => false });
  assert.deepEqual(supported, ["excel.read_range"]);
  assert.deepEqual(unsupportedReasons, {});
});

test("a verb whose requirement set is present is supported", () => {
  const verbs = { "excel.create_pivot": { host: "excel", requires: { set: "ExcelApi", version: "1.9" } } };
  assert.deepEqual(gateVerbs(verbs, { isSetSupported: () => true }).supported, ["excel.create_pivot"]);
});

test("a verb whose requirement set is missing is listed with the reason a person can read", () => {
  const verbs = { "excel.create_pivot": { host: "excel", requires: { set: "ExcelApi", version: "1.9" } } };
  const gated = gateVerbs(verbs, { isSetSupported: () => false });
  assert.deepEqual(gated.supported, []);
  assert.equal(gated.unsupportedReasons["excel.create_pivot"], "ExcelApi 1.9 is not available in this version of Excel");
});

test("with nothing to check against, every verb is offered rather than none", () => {
  const verbs = { "excel.create_pivot": { host: "excel", requires: { set: "ExcelApi", version: "1.9" } } };
  assert.deepEqual(gateVerbs(verbs, {}).supported, ["excel.create_pivot"]);
});

// ─────────────────────────────────────────────────────── building an adapter

test("without Office.js an adapter says which API is missing rather than failing obscurely", async () => {
  const saved = { Excel: globalThis.Excel, Word: globalThis.Word, PowerPoint: globalThis.PowerPoint, Office: globalThis.Office };
  delete globalThis.Excel;
  delete globalThis.Word;
  delete globalThis.PowerPoint;
  delete globalThis.Office;
  try {
    await assert.rejects(() => createAdapterFor("excel"), /Office\.js is not loaded/);
    await assert.rejects(() => createAdapterFor("word"), /Office\.js is not loaded/);
    await assert.rejects(() => createAdapterFor("powerpoint"), /Office\.js is not loaded/);
  } finally {
    for (const [key, value] of Object.entries(saved)) if (value !== undefined) globalThis[key] = value;
  }
});

test("a host with no adapter at all is an error naming the host", async () => {
  await assert.rejects(() => createAdapterFor("visio"), /no adapter for host visio/);
});

// ─────────────────────────────────────────────────────── a matrix for Excel

test("a jagged matrix is padded to a rectangle, because Excel writes rectangles", () => {
  assert.deepEqual(normalizeMatrix([[1, 2], [3]]), { matrix: [[1, 2], [3, ""]], rows: 2, cols: 2 });
});

test("a single value is a one-cell matrix", () => {
  assert.deepEqual(normalizeMatrix(5), { matrix: [[5]], rows: 1, cols: 1 });
});

test("a one-dimensional array is one row", () => {
  assert.deepEqual(normalizeMatrix([1, 2]), { matrix: [[1, 2]], rows: 1, cols: 2 });
});

test("null and undefined become empty cells, not the text 'null'", () => {
  assert.deepEqual(normalizeMatrix([[1, null]]).matrix, [[1, ""]]);
});

test("an object in a cell is written as JSON rather than [object Object]", () => {
  assert.deepEqual(normalizeMatrix([[{ a: 1 }]]).matrix, [['{"a":1}']]);
});

test("booleans and strings pass through as themselves", () => {
  assert.deepEqual(normalizeMatrix([[true, "x"]]).matrix, [[true, "x"]]);
});

test("an empty matrix is refused, because there is nothing to write", () => {
  assert.throws(() => normalizeMatrix([]), /non-empty 2D array of rows/);
  assert.throws(() => normalizeMatrix(null), /non-empty 2D array of rows/);
});

test("a matrix of empty rows is refused too", () => {
  assert.throws(() => normalizeMatrix([[], []]), /at least one cell/);
});

// ─────────────────────────────────────────────────────── pasted text → cells

test("a tab-separated block becomes rows and columns", () => {
  assert.deepEqual(parseTextForExcel("a\tb\n1\t2"), { isTable: true, matrix: [["a", "b"], [1, 2]], rows: 2, cols: 2 });
});

test("a single number is one cell, and is a number", () => {
  assert.deepEqual(parseTextForExcel("42"), { isTable: false, matrix: [[42]], rows: 1, cols: 1 });
});

test("a single word stays text", () => {
  assert.deepEqual(parseTextForExcel("hello").matrix, [["hello"]]);
});

test("a code with leading zeros keeps them, because 007 is not seven", () => {
  assert.deepEqual(parseTextForExcel("007").matrix, [["007"]]);
});

test("a formula stays a formula", () => {
  assert.deepEqual(parseTextForExcel("=SUM(A1)").matrix, [["=SUM(A1)"]]);
});

test("newlines with no tabs are still rows", () => {
  const parsed = parseTextForExcel("one\ntwo\nthree");
  assert.equal(parsed.isTable, true);
  assert.equal(parsed.rows, 3);
});

test("a trailing newline does not add an empty row", () => {
  assert.equal(parseTextForExcel("one\ntwo\n").rows, 2);
});

test("Windows line endings are handled", () => {
  assert.equal(parseTextForExcel("a\r\nb\r\n").rows, 2);
});

test("a ragged block is padded, so a paste never lands half-written", () => {
  assert.deepEqual(parseTextForExcel("a\tb\nc").matrix, [["a", "b"], ["c", ""]]);
});

// ─────────────────────────────────────────────────────── cells → text

test("a matrix reads back as tab-separated lines", () => {
  assert.equal(formatMatrixAsTsv([[1, 2], [3, 4]]), "1\t2\n3\t4");
});

test("an empty cell is an empty field, not the word null", () => {
  assert.equal(formatMatrixAsTsv([[1, null]]), "1\t");
});

test("something that is not a matrix is its own string", () => {
  assert.equal(formatMatrixAsTsv("x"), "x");
  assert.equal(formatMatrixAsTsv(null), "");
});

// ─────────────────────────────────────────────────────── "Sheet1!A1:B2" as two fields

test("a range that names its sheet is split into the two things the API wants", () => {
  assert.deepEqual(splitSheetRange("Sheet1!A1:B2"), { sheet: "Sheet1", range: "A1:B2" });
});

test("a quoted sheet name is unquoted, and its doubled apostrophes undone", () => {
  assert.deepEqual(splitSheetRange("'Q1 Sales'!A1"), { sheet: "Q1 Sales", range: "A1" });
  assert.deepEqual(splitSheetRange("'It''s'!A1"), { sheet: "It's", range: "A1" });
});

test("an explicit sheet wins, and embedded sheet prefix is stripped from range", () => {
  assert.deepEqual(splitSheetRange("Other!A1", "Sales"), { sheet: "Sales", range: "A1" });
});

test("a range with no sheet stays a range, with no sheet", () => {
  assert.deepEqual(splitSheetRange("A1:B2"), { sheet: "", range: "A1:B2" });
});

test("nothing at all is two empty strings", () => {
  assert.deepEqual(splitSheetRange(""), { sheet: "", range: "" });
  assert.deepEqual(splitSheetRange(null), { sheet: "", range: "" });
});

// ─────────────────────────────────────────────────────── the manifest's address

test("the manifest is one file with one placeholder in it", () => {
  assert.equal(MANIFEST_FILE, "manifest.xml");
  assert.match(manifestSource(), new RegExp(PAGES_PLACEHOLDER));
});

test("the Outlook manifest is a MailApp manifest, and is a separate file", () => {
  assert.ok(outlookManifestSource().length > 100);
});

test("a Pages URL gains the trailing slash Office needs", () => {
  assert.equal(normalisePagesUrl("https://user.github.io/llm-office"), "https://user.github.io/llm-office/");
  assert.equal(normalisePagesUrl("https://user.github.io/llm-office/"), "https://user.github.io/llm-office/");
});

test("http is refused, because Office will not load a task pane from it", () => {
  assert.throws(() => normalisePagesUrl("http://user.github.io/x/"), /must be https, not http/);
});

test("a URL with a query or a fragment is refused", () => {
  assert.throws(() => normalisePagesUrl("https://u.github.io/x/?a=1"), /query or a fragment/);
  assert.throws(() => normalisePagesUrl("https://u.github.io/x/#top"), /query or a fragment/);
});

test("a URL with credentials in it is refused", () => {
  assert.throws(() => normalisePagesUrl("https://u:p@u.github.io/x/"), /username or a password/);
});

test("something that is not a URL is refused with an example of one", () => {
  assert.throws(() => normalisePagesUrl("nope"), /--url must be the https address/);
});

test("a repository's Pages address is derived from its remote, ssh or https", () => {
  assert.equal(pagesUrlFromRemote("git@github.com:Owner/repo.git"), "https://owner.github.io/repo/");
  assert.equal(pagesUrlFromRemote("https://github.com/Owner/repo"), "https://owner.github.io/repo/");
});

test("a repository named owner.github.io is served at the root, not under its name", () => {
  assert.equal(pagesUrlFromRemote("git@github.com:Owner/owner.github.io.git"), "https://owner.github.io/");
});

test("a remote that is not GitHub yields nothing", () => {
  assert.equal(pagesUrlFromRemote("https://gitlab.com/a/b"), null);
  assert.equal(pagesUrlFromRemote(""), null);
});

test("the environment variable is the first place an unnamed build looks", () => {
  const found = defaultPagesUrl({ env: { LLM_OFFICE_PAGES_URL: "https://x.test/a/" }, local: false });
  assert.deepEqual(found, { url: "https://x.test/a/", source: "LLM_OFFICE_PAGES_URL" });
});

test("with nothing to go on, there is no URL rather than a guessed one", () => {
  assert.equal(defaultPagesUrl({ env: {}, local: false, remote: null }), null);
});

test("a remote can be given rather than read from git", () => {
  const found = defaultPagesUrl({ env: {}, local: false, remote: "git@github.com:Owner/repo.git" });
  assert.equal(found.url, "https://owner.github.io/repo/");
  assert.match(found.source, /origin remote/);
});

test("rendering the manifest fills the placeholder with the URL", () => {
  const rendered = renderManifest({ pagesUrl: "https://u.github.io/llm-office/" });
  assert.equal(rendered.includes(PAGES_PLACEHOLDER), false);
  assert.ok(rendered.includes("https://u.github.io/llm-office/"));
});

test("a manifest rendered without a URL is refused, rather than shipped broken", () => {
  assert.throws(() => renderManifest({ pagesUrl: "" }), /needs the Pages URL/);
});

test("every occurrence of the placeholder is filled, not just the first", () => {
  const rendered = renderManifest({
    pagesUrl: "https://u.github.io/x/",
    source: `<a>${PAGES_PLACEHOLDER}</a><b>${PAGES_PLACEHOLDER}</b>`,
  });
  assert.equal(rendered, "<a>https://u.github.io/x/</a><b>https://u.github.io/x/</b>");
});

test("the add-in id is read from the manifest, and is a GUID", () => {
  const id = manifestId(manifestSource());
  assert.match(id, /^[0-9a-fA-F-]{36}$/);
});

test("a manifest with no id is refused, because the sideloader needs it", () => {
  assert.throws(() => manifestId("<OfficeApp/>"), /no <Id> GUID/);
});
