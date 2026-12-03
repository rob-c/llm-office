// Anchors and citations: where a claim about the document points, and how it is drawn.
//
// The renderer is fed half-written Markdown on every streamed chunk, so it is tested with
// input that is not finished as well as input that is: an open code fence, a table with only
// its header, a list that changes kind. Nothing here reaches the network, and nothing renders
// a live `https:` link — that is the point of the escaping.

import assert from "node:assert/strict";
import test from "node:test";

import { excelAnchor, hashText, linkifyCitations, parseAnchor, pptAnchor, renderMarkdown, wordAnchor } from "../src/core/citations.js";

// ────────────────────────────────────────────────────────────────── anchors

test("an anchor is a string a person can read and a program can parse", () => {
  assert.equal(excelAnchor("Sheet1", "B12"), "excel:Sheet1!B12");
  assert.equal(wordAnchor(14, "the paragraph's words"), `word:¶14#${hashText("the paragraph's words")}`);
  assert.equal(pptAnchor(2, "Title 1"), "ppt:2/Title 1");
  assert.equal(pptAnchor(2), "ppt:2", "a slide with no shape named is the whole slide");
});

test("the same text hashes to the same short code, and different text does not", () => {
  assert.equal(hashText("  Analysis of Q3  "), hashText("Analysis of Q3"), "trimmed before hashing");
  assert.notEqual(hashText("Analysis of Q3"), hashText("Analysis of Q4"));
  assert.match(hashText("anything"), /^[0-9a-f]{4}$/);
  assert.match(hashText(null), /^[0-9a-f]{4}$/, "nothing still hashes");
  assert.equal(hashText("x".repeat(500)), hashText("x".repeat(120)), "only the first 120 characters are hashed");
});

test("every anchor parses back to what it was made from, and nonsense is null", () => {
  assert.deepEqual(parseAnchor("excel:Sheet1!B12"), { kind: "excel", sheet: "Sheet1", address: "B12" });
  assert.deepEqual(parseAnchor("excel:My Sheet"), { kind: "excel", sheet: "My Sheet" });
  assert.deepEqual(parseAnchor("word:¶14#a1b2"), { kind: "word", index: 14, hash: "a1b2" });
  assert.deepEqual(parseAnchor("word:14"), { kind: "word", index: 14, hash: null });
  assert.deepEqual(parseAnchor("word:later on"), { kind: "word", raw: "later on" });
  assert.deepEqual(parseAnchor("ppt:2/Title 1"), { kind: "ppt", slide: 2, shape: "Title 1" });
  assert.deepEqual(parseAnchor("ppt:0"), { kind: "ppt", slide: 0, shape: null });
  assert.deepEqual(parseAnchor("ppt:1/Group/Shape"), { kind: "ppt", slide: 1, shape: "Group/Shape" }, "a shape name may hold a slash");
  assert.deepEqual(parseAnchor("outlook:message-1"), { kind: "outlook", raw: "message-1" });
  assert.equal(parseAnchor("https://example.test"), null, "a web address is not an anchor");
  assert.equal(parseAnchor(null), null);
  assert.equal(parseAnchor(42), null);
});

// ───────────────────────────────────────────────────────────────── rendering

test("Markdown becomes safe HTML: everything is escaped first, and nothing is clickable but a citation", () => {
  const html = renderMarkdown('A <script>alert("x")</script> & a "quote"');
  assert.ok(!html.includes("<script>"), "a script tag in the model's text does not survive");
  assert.ok(html.includes("&lt;script&gt;"));
  assert.ok(html.includes("&amp;"));
  assert.equal(renderMarkdown(undefined), "", "nothing renders as nothing");
  assert.equal(renderMarkdown(""), "");
  const link = renderMarkdown("see [the docs](https://example.test/page) for more");
  assert.ok(!link.includes("<a "), "no live link: a clickable https: in a pane beside a confidential document is a phishing channel");
  assert.match(link, /<span class="url">the docs \(https:\/\/example\.test\/page\)<\/span>/);
});

test("paragraphs, lists, headings, rules, quotes and code all come out as themselves", () => {
  const paragraphs = renderMarkdown("first line\nsecond line\n\nanother paragraph");
  assert.equal(paragraphs, "<p>first line<br>second line</p><p>another paragraph</p>");

  assert.equal(renderMarkdown("- one\n- two"), "<ul><li>one</li><li>two</li></ul>");
  assert.equal(renderMarkdown("1. one\n2. two"), "<ol><li>one</li><li>two</li></ol>");
  assert.equal(renderMarkdown("* star\n* bulb"), "<ul><li>star</li><li>bulb</li></ul>", "a star is a bullet, as Markdown says");
  assert.equal(renderMarkdown("• a\n• b"), "<ul><li>a</li><li>b</li></ul>", "and so is a printed bullet");
  // A list that changes kind closes the first one.
  assert.equal(renderMarkdown("- one\n1. two"), "<ul><li>one</li></ul><ol><li>two</li></ol>");
  // Text after a list, and a list after text.
  assert.equal(renderMarkdown("- one\nafter"), "<ul><li>one</li></ul><p>after</p>");
  assert.equal(renderMarkdown("before\n- one"), "<p>before</p><ul><li>one</li></ul>");

  assert.equal(renderMarkdown("### A heading ###"), '<p class="md-h">A heading</p>', "an H1 has no place in a 320 px pane");
  assert.equal(renderMarkdown("---"), "<hr>");
  assert.equal(renderMarkdown("***"), "<hr>");
  assert.equal(renderMarkdown("___"), "<hr>");
  assert.equal(renderMarkdown("> quoted"), "<blockquote>quoted</blockquote>");
  assert.equal(renderMarkdown(">quoted"), "<blockquote>quoted</blockquote>");
});

test("a code fence is verbatim, and an unclosed one is still a fence", () => {
  const closed = renderMarkdown("before\n```\nlet x = 1 < 2;\n```\nafter");
  assert.equal(closed, '<p>before</p><pre class="md-code"><code>let x = 1 &lt; 2;</code></pre><p>after</p>');
  const streaming = renderMarkdown("```js\nhalf a line");
  assert.equal(streaming, '<pre class="md-code"><code>half a line</code></pre>', "while streaming, the fence has no end yet");
  // Text inside a fence is not read as emphasis or as a citation.
  assert.equal(renderMarkdown("```\n**not bold**\n```"), '<pre class="md-code"><code>**not bold**</code></pre>');
});

test("a table needs its divider, and a half-written one is still a table", () => {
  const table = renderMarkdown("| Name | Score |\n|---|---|\n| Ada | 90 |\n| Grace | 91 |");
  assert.equal(
    table,
    '<div class="md-table"><table><thead><tr><th scope="col">Name</th><th scope="col">Score</th></tr></thead>' +
      "<tbody><tr><td>Ada</td><td>90</td></tr><tr><td>Grace</td><td>91</td></tr></tbody></table></div>",
  );
  // A short row is padded, not shifted: the columns still line up.
  assert.match(renderMarkdown("| a | b |\n|---|---|\n| only |"), /<td>only<\/td><td><\/td>/);
  // A pipe line with no divider is just text.
  assert.equal(renderMarkdown("| a | b |"), "<p>| a | b |</p>");
  // A divider with no row above it is text too, and a table at the very end of the text works.
  assert.equal(renderMarkdown("|---|---|"), "<p>|---|---|</p>");
  assert.match(renderMarkdown("| h |\n| --- |"), /<table><thead><tr><th scope="col">h<\/th><\/tr><\/thead>/);
});

test("emphasis, code spans and strikethrough, with the code lifted out first", () => {
  assert.equal(renderMarkdown("**bold** and *italic* and ~~gone~~"), "<p><strong>bold</strong> and <em>italic</em> and <del>gone</del></p>");
  assert.equal(renderMarkdown("__bold__ and _italic_"), "<p><strong>bold</strong> and <em>italic</em></p>");
  // "=B2*C2" in backticks is a formula, not emphasis.
  assert.equal(renderMarkdown("`=B2*C2`"), "<p><code>=B2*C2</code></p>");
  assert.equal(renderMarkdown("an * alone"), "<p>an * alone</p>", "a star with nothing to italicise is a star");
  assert.equal(renderMarkdown("_not italic"), "<p>_not italic</p>");
  assert.equal(renderMarkdown("**unclosed"), "<p>**unclosed</p>");
});

test("an office: link becomes a citation chip, escaped, and a javascript: link does not become anything", () => {
  const chip = renderMarkdown("[Sheet1!B12](office:excel:Sheet1!B12)");
  assert.match(chip, /<button class="citation" type="button" data-anchor="excel:Sheet1!B12" title="Go to Sheet1!B12">Sheet1!B12<\/button>/);
  // A label with a quote in it cannot break out of the attribute.
  const risky = renderMarkdown('[a "b"](office:excel:Sheet1!A1)');
  assert.ok(!risky.includes('title="Go to a "'), "the label is escaped inside the attribute");
  const danger = renderMarkdown("[click](javascript:alert(1))");
  assert.ok(!danger.includes("<button"), "a scheme that is not office: is never a chip");
  assert.match(danger, /<span class="url">/);
});

// ──────────────────────────────────────────────────── model citations, per host

test("a model's [Sheet1!B12] becomes an office: link, and a quoted formula is left alone", () => {
  assert.equal(linkifyCitations("as in [Sheet1!B12]"), "as in [Sheet1!B12](office:excel:Sheet1!B12)");
  // An absolute address has to name its sheet: [Sheet1!$B$12], with the dollars dropped.
  assert.equal(linkifyCitations("see [Sheet1!$B$12]"), "see [Sheet1!$B$12](office:excel:Sheet1!B12)", "dollar signs are not part of the anchor");
  assert.equal(linkifyCitations("see [$B$12]"), "see [$B$12]", "an address with no sheet is not a citation the model can make");
  assert.equal(linkifyCitations("[My Sheet!A1:B2]"), "[My Sheet!A1:B2](office:excel:My Sheet!A1:B2)");
  assert.equal(linkifyCitations("`[Sheet1!B12]`"), "`[Sheet1!B12]`", "a citation inside backticks is a quotation, not a claim");
  assert.equal(linkifyCitations("```\n[Sheet1!B12]\n```"), "```\n[Sheet1!B12]\n```", "and so is one inside a fence");
  assert.equal(linkifyCitations("nothing to cite"), "nothing to cite");
  assert.equal(linkifyCitations(null), "");
});

test("Word and PowerPoint have their own citation shapes, and PowerPoint counts slides from one", () => {
  assert.equal(linkifyCitations("see [¶14]", { host: "word" }), "see [¶14](office:word:¶14)");
  assert.equal(linkifyCitations("[¶ 3 – 5]", { host: "word" }), "[¶3–5](office:word:¶3)");
  assert.equal(linkifyCitations("[¶3-5]", { host: "word" }), "[¶3–5](office:word:¶3)", "a hyphen reads as a range too");
  assert.equal(linkifyCitations("on [slide 3]", { host: "powerpoint" }), "on [slide 3](office:ppt:2)");
  assert.equal(linkifyCitations("on [Slides 2-4]", { host: "ppt" }), "on [slide 2–4](office:ppt:1)");
  assert.equal(linkifyCitations("on [slide 0]", { host: "ppt" }), "on [slide 0](office:ppt:0)", "slide 0 cannot go below zero");
  assert.equal(linkifyCitations("[Sheet1!B12]", { host: "word" }), "[Sheet1!B12]", "a host does not cite another host's shapes");
  assert.equal(linkifyCitations("[¶14]", { host: "outlook" }), "[¶14]");
});
