// Anchors, citations, and the markdown the pane renders straight into the DOM.
//
// Every string a model writes ends up in a 320-pixel pane next to a confidential
// document, so the renderer's job is not "look nice": it is to escape first, build only
// the tags this module writes, and make an `https:` link inert. The tests below pin both
// halves — the anchors that survive the document moving, and the HTML that cannot.

import assert from "node:assert/strict";
import test from "node:test";
import {
  excelAnchor,
  hashText,
  linkifyCitations,
  parseAnchor,
  pptAnchor,
  renderMarkdown,
  wordAnchor,
} from "../src/core/citations.js";

// ─────────────────────────────────────────────────────── text hashes

test("hashText is stable: the same paragraph hashes the same twice", () => {
  assert.equal(hashText("Hello world"), hashText("Hello world"));
  assert.equal(hashText("Hello world"), "594d");
  assert.equal(hashText(null), hashText(""));
});

test("hashText is four hex characters, always", () => {
  for (const text of ["", "a", "hello", "x".repeat(400), "unïcode ✅"]) {
    assert.match(hashText(text), /^[0-9a-f]{4}$/, text.slice(0, 12));
  }
});

test("hashText trims, so trailing whitespace does not break an anchor", () => {
  assert.equal(hashText("  Hello world \n"), hashText("Hello world"));
});

test("hashText ignores text past 120 characters", () => {
  const base = "q".repeat(120);
  assert.equal(hashText(base + "something else entirely"), hashText(base));
});

test("a changed word changes the hash", () => {
  assert.notEqual(hashText("Hello world"), hashText("Hello worle"));
});

// ─────────────────────────────────────────────────────── anchors

test("excelAnchor reads as sheet!address", () => {
  assert.equal(excelAnchor("Sheet1", "B2:D20"), "excel:Sheet1!B2:D20");
});

test("wordAnchor carries the paragraph index and omits the hash when text is absent", () => {
  assert.equal(wordAnchor(14, "Hello world"), "word:¶14#594d");
  assert.equal(wordAnchor(14), "word:¶14");
  assert.equal(wordAnchor(14, null), "word:¶14");
  assert.equal(wordAnchor(14, ""), "word:¶14#811c");
  assert.deepEqual(parseAnchor(wordAnchor(14)), { kind: "word", index: 14, hash: null });
});

test("pptAnchor carries the slide and, when there is one, the shape", () => {
  assert.equal(pptAnchor(2, "Title 1"), "ppt:2/Title 1");
  assert.equal(pptAnchor(2, ""), "ppt:2");
  assert.equal(pptAnchor(2, null), "ppt:2");
});

test("every anchor this module writes is one it can read back", () => {
  assert.deepEqual(parseAnchor(excelAnchor("Sheet1", "B2")), { kind: "excel", sheet: "Sheet1", address: "B2" });
  assert.deepEqual(parseAnchor(wordAnchor(14, "Hello world")), { kind: "word", index: 14, hash: "594d" });
  assert.deepEqual(parseAnchor(pptAnchor(2, "Title 1")), { kind: "ppt", slide: 2, shape: "Title 1" });
});

test("parseAnchor reads an Excel sheet name out of quotes", () => {
  assert.deepEqual(parseAnchor("excel:'Q1 Sales'!B2"), { kind: "excel", sheet: "Q1 Sales", address: "B2" });
});

test("parseAnchor decodes a percent-encoded anchor", () => {
  assert.deepEqual(parseAnchor("excel:Sheet%201!B2"), { kind: "excel", sheet: "Sheet 1", address: "B2" });
});

test("parseAnchor survives a malformed escape rather than throwing", () => {
  assert.deepEqual(parseAnchor("excel:%E0%A4%A"), { kind: "excel", sheet: "%E0%A4%A" });
});

test("parseAnchor tolerates a Word anchor without the pilcrow or a hash", () => {
  assert.deepEqual(parseAnchor("word:14"), { kind: "word", index: 14, hash: null });
});

test("parseAnchor keeps an anchor it does not understand as raw text", () => {
  assert.deepEqual(parseAnchor("word:nonsense"), { kind: "word", raw: "nonsense" });
  assert.deepEqual(parseAnchor("outlook:abc"), { kind: "outlook", raw: "abc" });
});

test("parseAnchor refuses a string with no known scheme, or no string at all", () => {
  for (const bad of ["bad:1", "", "excel", null, undefined, 42, {}]) {
    assert.equal(parseAnchor(bad), null, String(bad));
  }
});

test("a PowerPoint anchor can carry a shape name with spaces", () => {
  assert.deepEqual(parseAnchor("ppt:3/Title 1"), { kind: "ppt", slide: 3, shape: "Title 1" });
});

// ─────────────────────────────────────────────────────── markdown: escaping

test("every tag in the model's text is escaped before anything else happens", () => {
  assert.equal(renderMarkdown("<script>alert(1)</script>"), "<p>&lt;script&gt;alert(1)&lt;/script&gt;</p>");
});

test("an ampersand is escaped once, not twice", () => {
  assert.equal(renderMarkdown("a & b"), "<p>a &amp; b</p>");
});

test("empty input renders as nothing", () => {
  assert.equal(renderMarkdown(""), "");
  assert.equal(renderMarkdown(null), "");
  assert.equal(renderMarkdown(undefined), "");
});

// ─────────────────────────────────────────────────────── markdown: blocks

test("a blank line closes a paragraph", () => {
  assert.equal(renderMarkdown("one\n\ntwo"), "<p>one</p><p>two</p>");
});

test("two lines in one paragraph become one paragraph with a break", () => {
  assert.equal(renderMarkdown("one\ntwo"), "<p>one<br>two</p>");
});

test("a heading is demoted to a bold line, because a pane has no room for an H1", () => {
  assert.equal(renderMarkdown("# Head"), '<p class="md-h">Head</p>');
  assert.equal(renderMarkdown("###### Deep"), '<p class="md-h">Deep</p>');
});

test("bullets make a list, and the list closes before the paragraph after it", () => {
  assert.equal(renderMarkdown("- a\n- b\n\npara"), "<ul><li>a</li><li>b</li></ul><p>para</p>");
});

test("numbered items make an ordered list", () => {
  assert.equal(renderMarkdown("1. a\n2. b"), "<ol><li>a</li><li>b</li></ol>");
});

test("switching from bullets to numbers closes one list and opens another", () => {
  assert.equal(renderMarkdown("- a\n1. b"), "<ul><li>a</li></ul><ol><li>b</li></ol>");
});

test("a horizontal rule is a rule", () => {
  assert.equal(renderMarkdown("---"), "<hr>");
  assert.equal(renderMarkdown("***"), "<hr>");
});

test("a quote becomes a blockquote", () => {
  assert.equal(renderMarkdown("> quoted"), "<blockquote>quoted</blockquote>");
});

test("a fenced block is verbatim, escaped, and keeps its own line breaks", () => {
  assert.equal(renderMarkdown("```\ncode <x>\n```"), '<pre class="md-code"><code>code &lt;x&gt;</code></pre>');
});

test("an unterminated fence still renders — a streamed reply is half-written", () => {
  assert.equal(renderMarkdown("```js\nlet a=1;\n"), '<pre class="md-code"><code>let a=1;\n</code></pre>');
});

test("a table with only its header rows still renders", () => {
  const html = renderMarkdown("| a | b |\n|---|---|");
  assert.match(html, /<thead><tr><th scope="col">a<\/th><th scope="col">b<\/th><\/tr><\/thead>/);
  assert.match(html, /<tbody><\/tbody>/);
});

test("a short body row is padded out to the header's width", () => {
  const html = renderMarkdown("| a | b |\n|---|---|\n| 1 |");
  assert.match(html, /<tr><td>1<\/td><td><\/td><\/tr>/);
});

// ─────────────────────────────────────────────────────── markdown: inline

test("bold, italic, and strikethrough are the only emphasis tags written", () => {
  assert.equal(renderMarkdown("**bold**"), "<p><strong>bold</strong></p>");
  assert.equal(renderMarkdown("*it*"), "<p><em>it</em></p>");
  assert.equal(renderMarkdown("_em_"), "<p><em>em</em></p>");
  assert.equal(renderMarkdown("~~gone~~"), "<p><del>gone</del></p>");
});

test("an underscore inside a word is not emphasis", () => {
  assert.equal(renderMarkdown("file_name_here"), "<p>file_name_here</p>");
});

test("a code span becomes a code tag and its contents are not read as emphasis", () => {
  assert.equal(renderMarkdown("text with `code` inline"), "<p>text with <code>code</code> inline</p>");
  assert.equal(renderMarkdown("`*not italic*`"), "<p><code>*not italic*</code></p>");
});

test("an https link is rendered as inert text, never as an anchor", () => {
  const html = renderMarkdown("[link](https://evil.example/x)");
  assert.equal(html, '<p><span class="url">link (https://evil.example/x)</span></p>');
  assert.ok(!html.includes("<a "), "no anchor tag may be produced");
});

test("an office: link becomes a citation button carrying the anchor", () => {
  const html = renderMarkdown("[Sheet1!B2](office:excel:Sheet1!B2)");
  assert.match(html, /<button class="cite" type="button" data-anchor="excel:Sheet1!B2"/);
});

test("a quote inside a citation title is escaped in the attribute", () => {
  const html = renderMarkdown('[He said "go"](office:excel:Sheet1!B2)');
  assert.match(html, /title="Go to He said &quot;go&quot;"/);
});

// ─────────────────────────────────────────────────────── linkifyCitations

test("an Excel citation becomes an office: link with the sheet and the address", () => {
  assert.equal(linkifyCitations("[Sheet1!B2]"), "[Sheet1!B2](office:excel:Sheet1!B2)");
});

test("an Excel citation strips dollars but keeps the address as written", () => {
  assert.equal(linkifyCitations("[Q1 Sales!$B$2:$C$3]"), "[Q1 Sales!$B$2:$C$3](office:excel:Q1%20Sales!B2:C3)");
});

test("a Word citation links on its host and spans a range", () => {
  assert.equal(linkifyCitations("[¶14]", { host: "word" }), "[¶14](office:word:¶14)");
  assert.equal(linkifyCitations("[¶4–¶9]", { host: "word" }), "[¶4–9](office:word:¶4–9)");
});

test("a slide citation counts from one for the reader and from zero for the tools", () => {
  assert.equal(linkifyCitations("[slide 3]", { host: "powerpoint" }), "[slide 3](office:ppt:2)");
  assert.equal(linkifyCitations("[Slides 2–3]", { host: "powerpoint" }), "[slide 2–3](office:ppt:1)");
});

test("a citation inside backticks is left alone — it is a quotation, not a claim", () => {
  assert.equal(linkifyCitations("`[Sheet1!B2]` stays code"), "`[Sheet1!B2]` stays code");
});

test("a citation inside a fenced block is left alone too", () => {
  const text = "```\n[Sheet1!B2]\n```";
  assert.equal(linkifyCitations(text), text);
});

test("another host's citation syntax is not linked", () => {
  assert.equal(linkifyCitations("[¶3]"), "[¶3]");
  assert.equal(linkifyCitations("[Sales!B2]", { host: "word" }), "[Sales!B2]");
  assert.equal(linkifyCitations("[slide 4]", { host: "excel" }), "[slide 4]");
});

test("plain prose passes through unchanged", () => {
  assert.equal(linkifyCitations("no citations here"), "no citations here");
  assert.equal(linkifyCitations(null), "");
});

test("ordered lists preserve start numbers after nested bullets or blank lines, and linkifyCitations strips bogus file:// tails", () => {
  const md = "1. First\n2. Second\n- nested bullet\n3. Third\n\n4. Fourth";
  const html = renderMarkdown(md);
  assert.match(html, /<ol><li>First<\/li><li>Second<\/li><\/ol><ul><li>nested bullet<\/li><\/ul><ol start="3"><li>Third<\/li><\/ol><ol start="4"><li>Fourth<\/li><\/ol>/);

  assert.equal(linkifyCitations("See [Sheet1!A2:A7](file://Sheet1!A2:A7) now"), "See [Sheet1!A2:A7](office:excel:Sheet1!A2:A7) now");
  assert.equal(linkifyCitations("Already [Sheet1!A2:A7](office:excel:Sheet1!A2:A7)"), "Already [Sheet1!A2:A7](office:excel:Sheet1!A2:A7)");
});
