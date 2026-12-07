// The write-path fence: nothing this add-in writes may make Office contact another site.
//
// A CSP stops the *pane* from reaching the network. A file is the other way out — a
// formula, a field or a linked object written into it makes Office fetch something long
// after the pane has gone, on somebody else's instruction. So every mutating verb passes
// its arguments through this module first, and these tests are the list of what gets
// refused and what is deliberately allowed through.

import assert from "node:assert/strict";
import test from "node:test";
import { externalReferenceIn, externalReferencesIn, refusalFor, refuseExternalWrite } from "../src/core/external.js";
import { CODES } from "../src/core/errors.js";

// ─────────────────────────────────────────────────────── Excel: what is refused

const EXCEL_REFUSALS = [
  ['=WEBSERVICE("https://api.example/rate")', "WEBSERVICE"],
  ['=image("https://example.com/a.png")', "IMAGE"],
  ["=RTD(\"prog.id\",,\"topic\")", "RTD"],
  ["=CUBE.MEMBERPROPERTY(\"x\")", "CUBE"],
  ['=WEBSERVICE("https://x")', "WEBSERVICE"],
  ["=[Book2.xlsx]Sheet1!A1", "external-workbook"],
  ["='https://example.com/data'!A1", "external-sheet"],
  ["file:///C:/secrets.csv", "file-path"],
  ["\\\\server\\share\\book.xlsx", "unc-path"],
];
for (const [text, id] of EXCEL_REFUSALS) {
  test(`Excel refuses ${id}: ${JSON.stringify(text)}`, () => {
    assert.equal(externalReferenceIn(text, "excel")?.id, id);
  });
}

test("query and path arguments are scanned, not just the formula argument", () => {
  const args = { sheet: "Sheet1", address: "A1", values: [["ok", "=WEBSERVICE(\"https://x\")"]] };
  const hits = externalReferencesIn(args, { host: "excel" });
  assert.equal(hits.length, 1);
  assert.equal(hits[0].path, "args.values[0][1]");
});

test("a hit inside a nested object is found, with the path that leads to it", () => {
  const hits = externalReferencesIn({ chart: { title: "=RTD(\"x\")" } }, { host: "excel" });
  assert.equal(hits[0].path, "args.chart.title");
});

// ─────────────────────────────────────────────────────── Excel: what is allowed

test("a hyperlink is allowed: it is a link somebody clicks, and it is visible", () => {
  assert.equal(externalReferenceIn('=HYPERLINK("https://example.com","open")', "excel"), null);
});

test("an ordinary formula is not an external reference", () => {
  assert.equal(externalReferenceIn("=SUM(B2:B9)/$C$1", "excel"), null);
});

test("a bare web address in cell text is not a fetch, so it is allowed", () => {
  assert.equal(externalReferenceIn("https://example.com/report", "excel"), null);
});

test("empty text is nothing to refuse", () => {
  for (const empty of ["", null, undefined]) assert.equal(externalReferenceIn(empty, "excel"), null);
});

// ─────────────────────────────────────────────────────── Word and PowerPoint

test("Word refuses a field that loads another file", () => {
  assert.equal(externalReferenceIn("{INCLUDETEXT \"C:\\\\a.docx\"}", "word")?.id, "INCLUDETEXT");
  assert.equal(externalReferenceIn("{INCLUDEPICTURE \"https://x/a.png\"}", "word")?.id, "INCLUDEPICTURE");
});

test("Word and PowerPoint refuse a DDE field, which starts another program", () => {
  assert.equal(externalReferenceIn("{DDE excel|sheet!a1}", "word")?.id, "DDE");
  assert.equal(externalReferenceIn("{DDEAUTO calc}", "powerpoint")?.id, "DDE");
});

test("Word refuses a LINK field tying the document to another one", () => {
  assert.equal(externalReferenceIn('{LINK Word.Document "a.docx"}', "word")?.id, "LINK-field");
});

test("Word refuses OOXML that points outside the file", () => {
  assert.equal(externalReferenceIn('<Relationship TargetMode="External" />', "word")?.id, "ooxml-external-relationship");
  assert.equal(externalReferenceIn("<w:attachedTemplate r:id=\"x\"/>", "word")?.id, "ooxml-attached-template");
  assert.equal(externalReferenceIn("<w:altChunk r:id=\"x\"/>", "word")?.id, "ooxml-altchunk");
  assert.equal(externalReferenceIn('<a:blip r:link="rId1"/>', "powerpoint")?.id, "ooxml-linked-image");
});

test("a spreadsheet formula mentioned in Word prose is prose, not a data feed", () => {
  assert.equal(externalReferenceIn("Type RTD ( then the topic name", "word"), null);
  assert.equal(externalReferenceIn("=WEBSERVICE(\"x\")", "word"), null);
});

test("the field rules apply to PowerPoint too", () => {
  assert.equal(externalReferenceIn("{INCLUDETEXT \"x\"}", "powerpoint")?.id, "INCLUDETEXT");
});

// ─────────────────────────────────────────────────────── the sentence

test("the refusal names the host, the verb, the reason and what was found", () => {
  const message = refusalFor({
    host: "excel",
    verb: "excel.write_range",
    args: { values: [['=WEBSERVICE("https://x")']] },
  });
  assert.match(message, /^Excel will not be asked to fetch anything from outside this file/);
  assert.match(message, /so excel\.write_range was refused/);
  assert.match(message, /WEBSERVICE asks a website for a value/);
  assert.match(message, /Found in args\.values\[0\]\[0\]/);
});

test("the refusal says what to write instead, because the model reads it too", () => {
  const message = refusalFor({ host: "excel", verb: "excel.write_range", args: { values: [["=RTD(\"x\")"]] } });
  assert.match(message, /Write the value itself/);
  assert.match(message, /put the address in a hyperlink/);
});

test("more than one hit is mentioned rather than hidden", () => {
  const message = refusalFor({
    host: "excel",
    verb: "excel.write_range",
    args: { values: [["=RTD(\"a\")", "=RTD(\"b\")", "=RTD(\"c\")"]] },
  });
  assert.match(message, /\(and 2 more like it\)/);
});

test("a long value is shortened in the refusal rather than pasted whole", () => {
  const message = refusalFor({
    host: "excel",
    verb: "excel.write_range",
    args: { values: [[`=WEBSERVICE("https://x/${"a".repeat(300)}")`]] },
  });
  assert.match(message, /…/);
});

test("a clean write has no refusal at all", () => {
  assert.equal(refusalFor({ host: "excel", verb: "excel.write_range", args: { values: [[1, 2]] } }), null);
});

test("a refusal is a HostError with the argument code, so the tool result carries it", () => {
  try {
    refuseExternalWrite({ host: "word", verb: "word.insert_paragraph", args: { text: "{INCLUDEPICTURE \"x\"}" } });
    assert.fail("should have thrown");
  } catch (err) {
    assert.equal(err.code, CODES.INVALID);
    assert.match(err.message, /Word will not be asked to fetch anything/);
  }
});

test("a clean write passes through the fence without throwing", () => {
  assert.doesNotThrow(() =>
    refuseExternalWrite({ host: "word", verb: "word.insert_paragraph", args: { text: "A normal paragraph." } }),
  );
});

test("an unknown host still gets the general rules, and a general name", () => {
  assert.equal(externalReferenceIn('<Relationship TargetMode="External" />', "visio")?.id, "ooxml-external-relationship");
  const message = refusalFor({ host: "visio", verb: "visio.draw", args: { x: '<Relationship TargetMode="External"/>' } });
  assert.match(message, /^Office will not be asked/);
});

test("Word field and OOXML rules are scoped to field/OOXML verbs so normal prose is not refused", () => {
  assert.equal(refusalFor({ host: "word", verb: "word.insert_text", args: { text: "We should link Excel data and discuss DDE history." } }), null);
  assert.equal(refusalFor({ host: "word", verb: "word.replace_paragraph", args: { index: 0, text: 'Docs mention TargetMode="External" and <a href="https://example.com">link</a>' } }), null);
  assert.match(refusalFor({ host: "word", verb: "word.insert_ooxml", args: { ooxml: "{DDE excel|sheet!a1}" } }), /DDE/);
  assert.match(refusalFor({ host: "word", verb: "word.insert_field", args: { field: 'LINK Excel.Sheet "a.xlsx"' } }), /LINK field/);
  assert.match(refusalFor({ host: "word", verb: "word.insert_toc", args: { ooxml: '<w:attachedTemplate r:id="r1"/>' } }), /attached template/);
});

test("standard OOXML hyperlink relationships are exempted so Word header/footer Undo works", () => {
  const hyperlinkRel =
    '<pkg:package><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/></pkg:package>';
  assert.equal(
    refusalFor({ host: "word", verb: "word.update_headers_footers", args: { per_section: [{ section: 0, header_ooxml: hyperlinkRel }] } }),
    null,
  );
  assert.equal(refusalFor({ host: "word", verb: "word.insert_ooxml", args: { ooxml: hyperlinkRel } }), null);
  const externalImageRel =
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://evil.example/a.png" TargetMode="External"/>';
  assert.match(
    refusalFor({ host: "word", verb: "word.update_headers_footers", args: { per_section: [{ section: 0, header_ooxml: externalImageRel }] } }),
    /TargetMode="External"/,
  );
});

test("Excel formula external-fetch rules require a leading equals sign so normal text is not refused", () => {
  for (const label of ["RTD (Ready-To-Drink)", "Product image (front)", "Ice cube (3D)", "Webservice (REST)"]) {
    assert.equal(externalReferenceIn(label, "excel"), null, `${label} should be allowed`);
    assert.equal(refusalFor({ host: "excel", verb: "excel.write_range", args: { values: [[label]] } }), null);
  }
  assert.equal(externalReferenceIn('  =IMAGE("https://evil.test/a.png")', "excel")?.id, "IMAGE");
  assert.equal(externalReferenceIn('=RTD("prog",,"topic")', "excel")?.id, "RTD");
  assert.equal(externalReferenceIn('=CUBEVALUE("conn","[Measures].[Sales]")', "excel")?.id, "CUBE");
});
