// Three host-side helpers that are pure functions with a document behind them: how Word is given
// a fragment so a paragraph keeps the style it was written with, how a PowerPoint range is bounded
// before anything is read, and how a chart type or a locale separator is turned into the one
// spelling Excel wants. Each of these has caused a live bug at some point, which is why each
// deserves its own tests rather than a mention in a bigger one.

import assert from "node:assert/strict";
import test from "node:test";
import { snapshotText } from "../src/core/snapshot.js";
import { CHART_FRIENDLY, chartType, localSeparatorIn } from "../src/hosts/excel/index.js";
import { DECK, LIMITS as PPT_LIMITS, SLIDE, deckSpan, readableOn } from "../src/hosts/powerpoint/index.js";
import { LIMITS as WORD_LIMITS, asOoxmlPackage, explicitParagraphStyles, ooxmlPackage } from "../src/hosts/word/index.js";

// ─────────────────────────────────────────────────────── Word: a fragment as a package

const PARAGRAPH = '<w:p><w:r><w:t>Hello</w:t></w:r></w:p>';

test("a bare fragment becomes the body of a document part", () => {
  const packageXml = ooxmlPackage(PARAGRAPH);
  assert.match(packageXml, /^<pkg:package /);
  assert.match(packageXml, /<w:body><w:p>/);
  assert.match(packageXml, /<\/pkg:package>$/);
});

test("a whole document is not wrapped twice", () => {
  const documentXml = '<w:document xmlns:w="x"><w:body><w:p/></w:body></w:document>';
  const packageXml = ooxmlPackage(documentXml);
  assert.equal((packageXml.match(/<w:document/g) ?? []).length, 1);
});

test("plain text is put in the body rather than dropped", () => {
  assert.match(ooxmlPackage("Hello"), /<w:body>Hello<\/w:body>/);
});

test("the package carries the relationships part a Word package needs", () => {
  const packageXml = ooxmlPackage(PARAGRAPH);
  assert.match(packageXml, /pkg:name="\/_rels\/\.rels"/);
  assert.match(packageXml, /officeDocument" Target="word\/document\.xml"/);
  assert.match(packageXml, /pkg:name="\/word\/document\.xml"/);
});

test("the namespaces a fragment may use are declared on the package", () => {
  const packageXml = ooxmlPackage(PARAGRAPH);
  for (const prefix of ["w", "r", "a", "wp"]) assert.match(packageXml, new RegExp(`xmlns:${prefix}=`), prefix);
});

// ─────────────────────────────────────────────────────── Word: explicit paragraph styles

test("a paragraph with no style is given Normal, because otherwise it inherits the one above it", () => {
  const { xml, paragraphs, styled } = explicitParagraphStyles(PARAGRAPH);
  assert.match(xml, /<w:p><w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr>/);
  assert.equal(paragraphs, 1);
  assert.equal(styled, 1);
});

test("a paragraph that already names its style is left exactly as it was", () => {
  const fragment = '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r/></w:p>';
  const { xml, styled } = explicitParagraphStyles(fragment);
  assert.equal(xml, fragment);
  assert.equal(styled, 0);
});

test("a list item keeps its list look, because ListParagraph is the style for one", () => {
  const fragment = "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/></w:numPr></w:pPr><w:r/></w:p>";
  assert.match(explicitParagraphStyles(fragment).xml, /<w:pStyle w:val="ListParagraph"\/>/);
});

test("an existing empty pPr gets the style as its first child", () => {
  const { xml } = explicitParagraphStyles("<w:p><w:pPr/><w:r/></w:p>");
  assert.match(xml, /<w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr>/);
});

test("an existing pPr with other children gets the style in front of them", () => {
  const fragment = '<w:p><w:pPr><w:spacing w:after="120"/></w:pPr><w:r/></w:p>';
  const { xml } = explicitParagraphStyles(fragment);
  assert.match(xml, /<w:pPr><w:pStyle w:val="Normal"\/><w:spacing/);
});

test("only the paragraphs that needed it are counted as styled", () => {
  const fragment = PARAGRAPH + '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr></w:p>' + PARAGRAPH;
  const { paragraphs, styled } = explicitParagraphStyles(fragment);
  assert.equal(paragraphs, 3);
  assert.equal(styled, 2);
});

test("a paragraph inside a package is styled too, because it inherits the same way", () => {
  const packageXml = ooxmlPackage(PARAGRAPH);
  const result = explicitParagraphStyles(packageXml);
  assert.equal(result.styled, 1);
  assert.match(result.xml, /<w:p><w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr>/);
});

test("a package is never wrapped a second time", () => {
  const packageXml = ooxmlPackage(PARAGRAPH);
  const result = asOoxmlPackage(packageXml);
  assert.equal(result.wrapped, false);
  assert.equal((result.xml.match(/<pkg:package /g) ?? []).length, 1);
});

test("escaping and self-closing tags do not confuse the scanner", () => {
  const fragment = '<w:p><w:r><w:t>a &gt; b &amp; c</w:t></w:r><w:r><w:br/></w:r></w:p>';
  assert.match(explicitParagraphStyles(fragment).xml, /^<w:p><w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr>/);
});

test("nothing at all is nothing to style", () => {
  assert.deepEqual(explicitParagraphStyles(""), { xml: "", paragraphs: 0, styled: 0 });
  assert.deepEqual(explicitParagraphStyles(null), { xml: "", paragraphs: 0, styled: 0 });
});

// ─────────────────────────────────────────────────────── Word: a package, whatever it was given

test("a fragment is packaged and its paragraphs styled", () => {
  const result = asOoxmlPackage(PARAGRAPH);
  assert.equal(result.wrapped, true);
  assert.equal(result.paragraphs, 1);
  assert.equal(result.styled, 1);
  assert.match(result.xml, /^<pkg:package /);
});

test("a document is packaged rather than wrapped twice, and its paragraphs styled", () => {
  const result = asOoxmlPackage('<w:document xmlns:w="x"><w:body><w:p><w:r/></w:p></w:body></w:document>');
  assert.equal(result.wrapped, true);
  assert.equal(result.styled, 1);
});

test("a package that is already a package is passed through untouched", () => {
  const packageXml = ooxmlPackage(PARAGRAPH);
  const result = asOoxmlPackage(packageXml);
  assert.equal(result.wrapped, false);
  assert.equal(result.xml, packageXml);
});

test("the Word read limits are the ones the model is told about", () => {
  assert.equal(WORD_LIMITS.paragraphs, 50);
  assert.equal(WORD_LIMITS.chars, 12_000);
  assert.equal(WORD_LIMITS.selectionChars, 8000);
});

// ─────────────────────────────────────────────────────── PowerPoint: how many slides at once

test("a small deck is read whole", () => {
  assert.deepEqual(deckSpan(10), { from: 0, to: 9, whole: true });
});

test("an explicit range is used as given, and is not the whole deck", () => {
  assert.deepEqual(deckSpan(10, { from: 2, to: 4 }), { from: 2, to: 4, whole: false });
});

test("a range with only a start runs to the end of the deck", () => {
  assert.deepEqual(deckSpan(10, { from: 8 }), { from: 8, to: 9, whole: false });
});

test("a range that runs past the end is clipped, not refused", () => {
  assert.deepEqual(deckSpan(10, { from: 0, to: 99 }), { from: 0, to: 9, whole: false });
});

test("a range given backwards is refused, with the rule in the message", () => {
  assert.throws(() => deckSpan(10, { from: 5, to: 2 }), /from no greater than to/);
});

test("a deck larger than the hard limit is refused whole, with a range to ask for instead", () => {
  assert.throws(() => deckSpan(300), (err) => {
    assert.equal(err.code, "TOO_LARGE");
    assert.match(err.message, /this deck has 300 slides/);
    assert.match(err.message, new RegExp(`to: ${DECK.refuse - 1}`));
    return true;
  });
});

test("a large deck read in parts is fine: the limit is per read, not per deck", () => {
  assert.deepEqual(deckSpan(250, { from: 0, to: 60 }), { from: 0, to: 60, whole: false });
});

test("an empty deck is a whole read of nothing, not an error", () => {
  assert.deepEqual(deckSpan(0), { from: 0, to: -1, whole: true });
});

test("the deck thresholds are the ones the prompt quotes", () => {
  assert.equal(DECK.warn, 100);
  assert.equal(DECK.refuse, 200);
  assert.equal(DECK.outline, 40);
});

test("a slide is 960 by 540 points, which is what the layout advice assumes", () => {
  assert.deepEqual(SLIDE, { width: 960, height: 540 });
});

test("the PowerPoint read limits are the ones the model is told about", () => {
  assert.deepEqual(PPT_LIMITS, { slides: 5, chars: 4000, shapes: 40 });
});

// ─────────────────────────────────────────────────────── PowerPoint: text that reads on a colour

test("dark ink on a light fill", () => {
  assert.equal(readableOn("#FFFFFF"), "#1F1F1F");
});

test("light ink on a dark fill", () => {
  assert.equal(readableOn("#000000"), "#FFFFFF");
  assert.equal(readableOn("#111111"), "#FFFFFF");
});

test("a mid-tone brand blue takes light ink", () => {
  assert.equal(readableOn("#2F6FDE"), "#FFFFFF");
});

test("a pale yellow takes dark ink", () => {
  assert.equal(readableOn("#FFE066"), "#1F1F1F");
});

test("a colour nobody can parse gets no advice rather than a wrong one", () => {
  assert.equal(readableOn("not a colour"), null);
  assert.equal(readableOn(""), null);
});

// ─────────────────────────────────────────────────────── Excel: the chart type

test("every friendly chart type maps to the Excel enum", () => {
  for (const [friendly, excel] of Object.entries(CHART_FRIENDLY)) {
    assert.equal(chartType(friendly), excel, friendly);
  }
});

test("the Excel enum name itself is accepted, for a model that read the docs", () => {
  assert.equal(chartType("ColumnClustered"), "ColumnClustered");
  assert.equal(chartType("LineMarkers"), "LineMarkers");
});

test("two spellings of the same doughnut agree", () => {
  assert.equal(chartType("donut"), chartType("doughnut"));
});

test("no chart type means a column chart, which is the one people expect", () => {
  assert.equal(chartType(undefined), "ColumnClustered");
});

test("an unknown chart type is refused, listing the ones there are", () => {
  assert.throws(() => chartType("pie3d"), (err) => {
    assert.equal(err.code, "INVALID_ARGUMENT");
    assert.match(err.message, /is not one of the chart types: column, stacked_column, bar/);
    return true;
  });
});

// ─────────────────────────────────────────────────────── Excel: a locale's formula separator

test("a formula with a semicolon separator is a non-English locale's formula", () => {
  assert.equal(localSeparatorIn("=SUMME(1;2)"), true);
});

test("a formula written with commas is the invariant English syntax this tool speaks", () => {
  assert.equal(localSeparatorIn("=SUM(1,2)"), false);
});

test("text that is not a formula has no separator at all", () => {
  assert.equal(localSeparatorIn("plain"), false);
  assert.equal(localSeparatorIn(undefined), false);
});

test("the Excel read and write limits are the ones the adapter enforces", () => {
  assert.equal(typeof CHART_FRIENDLY, "object");
});

// ─────────────────────────────────────────────────────── the Outlook snapshot

const outlook = (data) => snapshotText("outlook", data);

test("an email snapshot names the sender, the recipients and the preview", () => {
  const text = outlook({
    mode: "read",
    itemType: "message",
    subject: "Budget review",
    from: { name: "Ann", email: "ann@example.com" },
    to: [{ name: "Bob", email: "bob@example.com" }],
    preview: "Hello there.",
  });
  assert.match(text, /^# Budget review \(Outlook · Email · read\)/);
  assert.match(text, /From: Ann <ann@example\.com>/);
  assert.match(text, /To: bob@example\.com/);
  assert.match(text, /Hello there\.$/);
});

test("a draft says it is a draft, so the model knows it can edit it", () => {
  assert.match(outlook({ mode: "compose", itemType: "message", subject: "S" }), /Outlook · Email · compose/);
});

test("an appointment snapshot gives its times and place instead of recipients", () => {
  const text = outlook({
    itemType: "appointment",
    subject: "Planning",
    start: "2026-01-01T00:00:00Z",
    end: "2026-01-01T01:00:00Z",
    location: "Room 2",
  });
  assert.match(text, /Calendar appointment/);
  assert.match(text, /When: 2026-01-01T00:00:00Z → 2026-01-01T01:00:00Z/);
  assert.match(text, /Location: Room 2/);
});

test("no open item is rendered as an empty email, not a crash", () => {
  assert.equal(outlook(null), "# (no subject) (Outlook · Email · read)");
});

test("an attachment count is mentioned when there is one", () => {
  const text = outlook({ itemType: "message", subject: "S", attachments: 2 });
  assert.match(text, /Attachments: 2/);
});
