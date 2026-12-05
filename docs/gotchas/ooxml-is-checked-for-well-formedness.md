---
title: "Unclosed ooxml tags are refused here now, and the package guard is one layer up"
kind: "gotcha"
summary: "`<w:p>unclosed` used to reach Word and come back as a corrupt-part error; `asOoxmlPackage` now refuses unbalanced tags by name, and the package guard lives there rather than in the fragment rewriter."
tags: [word, ooxml, errors, testing, gotcha]
created: "2026-12-05T15:56:55.001Z"
updated: "2026-12-05T15:56:55.001Z"
---
Word's ooxml verbs promise to refuse "not XML at all" here, and `<w:p>unclosed` was not refused: the root-tag check found `w:p`, wrapped the fragment into a flat-OPC package, and handed it to `insertOoxml`, where Word answers about a corrupt part and gives the model nothing to act on. A tag-balance walk now refuses it by name: `ooxml must be well-formed XML: <w:p> is never closed`.

## The three layers, and which one owns what

```text
asOoxmlPackage(xml)              the entry point
  ├ root tag missing  → HostError INVALID_ARGUMENT "must be XML"
  ├ tags unbalanced   → HostError INVALID_ARGUMENT "must be well-formed XML: …"
  ├ root = pkg:package → returned untouched (the author's own document part)
  └ otherwise          → explicitParagraphStyles(fragment) → ooxmlPackage(...)

explicitParagraphStyles(fragment)   a fragment rewriter, and only that
  every <w:p> gets <w:pStyle> (Normal, or ListParagraph when it carries <w:numPr>)
  a paragraph that names its own style is untouched
  <w:pPr/> → filled in;  <w:pPr>…</w:pPr> → merged as first child
```

The package guard belongs to `asOoxmlPackage`, not to the rewriter — a test asserting "a package is left alone" against `explicitParagraphStyles` is testing the wrong layer and will fail, correctly.

## Why pure functions get their own test file

`explicitParagraphStyles` is string work on a fragment, so `test/word-paragraphs.test.mjs` asks it directly with eleven fixtures instead of driving Word through a double: `word/index.js` went 87.2% → 91.8% in one file, and each case is a sentence about paragraphs rather than a call log.
