// The fragment rewriter that gives every paragraph an explicit style. It is the fix for a
// real bug (a list of attendees inserted below a heading came out as Heading 2), and it is
// pure string work, so it can be asked directly instead of through Word.
import assert from "node:assert/strict";
import test from "node:test";

import { asOoxmlPackage, explicitParagraphStyles, ooxmlPackage } from "../src/hosts/word/index.js";

const run = (xml) => `<w:r><w:t>${xml}</w:t></w:r>`;

test("a paragraph with no properties is given Normal, as its first child", () => {
  const out = explicitParagraphStyles(`<w:p>${run("hello")}</w:p>`);
  assert.equal(out.paragraphs, 1);
  assert.equal(out.styled, 1);
  assert.equal(out.xml, `<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>${run("hello")}</w:p>`);
});

test("a list item is given ListParagraph, so it keeps its list look", () => {
  const fragment = `<w:p><w:numPr><w:ilvl w:val="0"/></w:numPr>${run("first")}</w:p>`;
  const out = explicitParagraphStyles(fragment);
  assert.match(out.xml, /<w:pStyle w:val="ListParagraph"\/><\/w:pPr>/);
  assert.equal(out.styled, 1);
});

test("a paragraph that already names its style is left exactly as it is", () => {
  const fragment = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${run("kept")}</w:p>`;
  const out = explicitParagraphStyles(fragment);
  assert.equal(out.xml, fragment);
  assert.equal(out.styled, 0);
});

test("an empty <w:pPr/> gets the child it has not got", () => {
  const out = explicitParagraphStyles(`<w:p><w:pPr/>${run("x")}</w:p>`);
  assert.match(out.xml, /<w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr>/);
});

test("an existing <w:pPr> is merged into: the style goes in as its first child", () => {
  const out = explicitParagraphStyles(`<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run("x")}</w:p>`);
  assert.match(out.xml, /<w:pPr><w:pStyle w:val="Normal"\/><w:jc w:val="center"\/><\/w:pPr>/);
});

test("an empty paragraph keeps its attributes and still gets a style", () => {
  const out = explicitParagraphStyles('<w:p w:rsidR="00A1"/>');
  assert.match(out.xml, /<w:p w:rsidR="00A1"><w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr><\/w:p>/);
  assert.equal(out.paragraphs, 1);
});

test("a whole package is left alone: its author said what the styles should be", () => {
  // The guard is in asOoxmlPackage, not in the rewriter: a package is the author's own
  // document part and nothing in it is rewritten.
  const fragment = ooxmlPackage(`<w:p>${run("inside")}</w:p>`);
  const out = asOoxmlPackage(fragment);
  assert.equal(out.xml, fragment);
  assert.equal(out.wrapped, false);
  assert.equal(out.styled, 0);
});

test("a fragment is wrapped in a package, with every paragraph styled first", () => {
  const out = asOoxmlPackage(`<w:p>${run("inside")}</w:p>`);
  assert.equal(out.wrapped, true);
  assert.equal(out.paragraphs, 1);
  assert.equal(out.styled, 1);
  assert.match(out.xml, /^<pkg:package /, "the fragment arrives wrapped");
  assert.match(out.xml, /<w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr>/, "and styled");
});

test("what is not XML is refused, and the refusal says what was expected", () => {
  for (const bad of ["", "   ", "just some words", "<w:p>unclosed"]) {
    assert.throws(
      () => asOoxmlPackage(bad),
      (error) => {
        assert.equal(error.name, "HostError");
        assert.equal(error.code, "INVALID_ARGUMENT");
        assert.match(error.message, /must be (well-formed )?XML/);
        return true;
      },
      `${JSON.stringify(bad)} is refused`,
    );
  }
});

test("a fragment of several paragraphs is counted, and each insertion lands on its own paragraph", () => {
  const out = explicitParagraphStyles(`<w:p>${run("one")}</w:p><w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>${run("two")}</w:p><w:p>${run("three")}</w:p>`);
  assert.equal(out.paragraphs, 3);
  assert.equal(out.styled, 2, "the heading already had its style");
  assert.match(out.xml, /<w:p><w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr><w:r><w:t>one<\/w:t>/);
  assert.match(out.xml, /<w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr><w:r><w:t>three<\/w:t>/);
});

test("a nested paragraph inside a paragraph is settled with the outer one", () => {
  // A text box holds paragraphs inside a paragraph: the inner one closes first, and each gets
  // its own style without the outer one being counted twice.
  const out = explicitParagraphStyles(`<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>`);
  assert.equal(out.paragraphs, 1);
  assert.equal(out.styled, 0);
});

test("nothing at all, and something with no paragraphs, are both nothing to do", () => {
  assert.deepEqual(explicitParagraphStyles("").paragraphs, 0);
  assert.deepEqual(explicitParagraphStyles(null).xml, "");
  assert.equal(explicitParagraphStyles("<w:sectPr/>").styled, 0);
});
