// The Office Common document bridge, without Office.
//
// The pane's smallest document API — read the selection, insert text — works through
// `Office.context.document` and `Office.CoercionType`, which is all a host without a
// host-specific API has. The fake below is that surface, callback style and all, so the two
// promises worth keeping can be checked here: a host that is not there says so, and a host that
// refuses says what it said.

import assert from "node:assert/strict";
import test from "node:test";
import { createOfficeHost } from "../src/ui/office-host.js";

/** `Office` as the Common API presents it: callback style, one document. */
function fakeOffice({ text = "selected text", failWith = null, host = null, noDocument = false } = {}) {
  const written = [];
  const office = {
    written,
    CoercionType: { Text: "text" },
    context: { host },
  };
  if (!noDocument) {
    office.context.document = {
      getSelectedDataAsync: (type, options, done) =>
        done(failWith ? { status: "failed", error: { message: failWith } } : { status: "succeeded", value: text }),
      setSelectedDataAsync: (value, options, done) => {
        written.push(value);
        done(failWith ? { status: "failed", error: { message: failWith } } : { status: "succeeded" });
      },
    };
  }
  return office;
}

const hostFor = (office) => createOfficeHost(office, { Excel: null, Word: null });

// ─────────────────────────────────────────────────────── what the host says it is

test("a document with no host-specific API is the generic kind", () => {
  assert.equal(hostFor(fakeOffice()).kind, "generic");
});

test("a document that is there is available, and one that is not is not", () => {
  assert.equal(hostFor(fakeOffice()).available, true);
  assert.equal(hostFor(null).available, false);
});

test("no Office at all is the 'none' kind, which the pane can check without throwing", () => {
  assert.equal(hostFor(null).kind, "none");
});

test("a document with no Common coercion type is not available, because there is nothing to read with", () => {
  const office = fakeOffice();
  delete office.CoercionType;
  assert.equal(createOfficeHost(office, { Excel: null, Word: null }).available, false);
});

test("the host reports Office's own name for the app it is in", () => {
  // A host name with no host-specific API available still identifies itself, so the prompt and
  // the catalogue agree about where the pane is running.
  assert.equal(hostFor(fakeOffice({ host: "Word" })).kind, "word");
  assert.equal(hostFor(fakeOffice({ host: "Excel" })).kind, "excel");
});

// ─────────────────────────────────────────────────────── reading the selection

test("the selection comes back as text", async () => {
  assert.deepEqual(await hostFor(fakeOffice({ text: "B2 and C3" })).readSelection(), { text: "B2 and C3", available: true });
});

test("an empty selection is empty text, not an error", async () => {
  assert.deepEqual(await hostFor(fakeOffice({ text: "" })).readSelection(), { text: "", available: true });
});

test("a selection of nothing at all reads as a value that is not a string, coerced", async () => {
  assert.equal((await hostFor(fakeOffice({ text: null })).readSelection()).text, "");
});

test("no document means no selection, said plainly rather than thrown", async () => {
  assert.deepEqual(await hostFor(null).readSelection(), { text: "", available: false });
});

test("a host that refuses to hand over the selection says what it said", async () => {
  await assert.rejects(() => hostFor(fakeOffice({ failWith: "the document is protected" })).readSelection(), /the document is protected/);
});

test("a host that throws synchronously is still a rejection, not a crash", async () => {
  const office = fakeOffice();
  office.context.document.getSelectedDataAsync = () => {
    throw new Error("Office is not ready");
  };
  await assert.rejects(() => hostFor(office).readSelection(), /Office is not ready/);
});

// ─────────────────────────────────────────────────────── inserting text

test("text goes to the selection, and the call reports success", async () => {
  const office = fakeOffice();
  assert.deepEqual(await hostFor(office).insertText("Hello"), { ok: true });
  assert.deepEqual(office.written, ["Hello"]);
});

test("what is written is exactly what was given, not stringified twice", async () => {
  const office = fakeOffice();
  await hostFor(office).insertText("a\tb\n1\t2");
  assert.deepEqual(office.written, ["a\tb\n1\t2"]);
});

test("a number is written as its string, because the Common API takes text", async () => {
  const office = fakeOffice();
  await hostFor(office).insertText(42);
  assert.deepEqual(office.written, ["42"]);
});

test("writing with no document open says there is nowhere to write", async () => {
  await assert.rejects(() => hostFor(null).insertText("x"), /no Office document is open/);
});

test("a read-only document's refusal is passed on as it was said", async () => {
  await assert.rejects(() => hostFor(fakeOffice({ failWith: "the document is read-only" })).insertText("x"), /read-only/);
});

// ─────────────────────────────────────────────────────── the host-specific APIs

test("an Excel call with no Excel API says which API is missing", async () => {
  await assert.rejects(() => hostFor(fakeOffice()).excelReadRange({}), /Excel host API is not available/);
});

test("a Word call with no Word API says which API is missing", async () => {
  await assert.rejects(() => hostFor(fakeOffice()).wordReadDocument(), /Word host API is not available/);
});

test("every Excel and Word entry point refuses in the same way when its API is absent", async () => {
  const host = hostFor(fakeOffice());
  const calls = [
    () => host.excelGetWorkbookInfo(),
    () => host.excelReadRange({}),
    () => host.excelWriteRange({ values: [[1]] }),
    () => host.excelFormatRange({}),
    () => host.excelCreateTable({}),
    () => host.excelClearRange({}),
    () => host.excelManageSheet({}),
    () => host.wordInsertTable({ rows: [[1]] }),
  ];
  for (const call of calls) await assert.rejects(call, /host API is not available/);
});

test("the host exposes exactly the document verbs the tool layer calls", () => {
  const host = hostFor(fakeOffice());
  assert.deepEqual(Object.keys(host).sort(), [
    "available",
    "excelClearRange",
    "excelCreateTable",
    "excelFormatRange",
    "excelGetWorkbookInfo",
    "excelManageSheet",
    "excelReadRange",
    "excelWriteRange",
    "insertText",
    "kind",
    "readSelection",
    "wordInsertTable",
    "wordReadDocument",
  ]);
});
