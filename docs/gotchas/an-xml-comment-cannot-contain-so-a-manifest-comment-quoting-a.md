---
title: "An XML comment cannot contain \"--\", so a manifest comment quoting a CLI flag breaks the manifest"
kind: "gotcha"
summary: "XML forbids \"--\" inside a comment; a manifest comment quoting `npm run build -- --pages` makes Office's manifest unparseable while looking fine in a diff. Check with xmllint, not a regex."
tags: [manifest, xml, build, tests, office]
created: "2026-12-03T08:52:30.554Z"
updated: "2026-12-03T08:52:30.554Z"
---
XML forbids the string `--` inside a comment, and `manifests/manifest.xml` is parsed by Office, so a comment that quotes a command line with a flag in it (`npm run build -- --pages …`) makes the whole manifest unparseable — while reading perfectly in a diff and passing any test that only greps for tags.

## What happened

The first version of the single manifest carried a header comment saying "`npm run sideload -- install` writes the same bytes…", and `scripts/build.mjs` injected a generated-by note reading "PLACEHOLDER: npm run build -- --pages <your pages url> replaces it." Both are invalid XML. `xmllint --noout dist/manifest.xml` said so at once:

    dist/manifest.xml:6: parser error : Comment must not contain '--' (double-hyphen)

The old per-host manifests had the same defect in the build note, so this was inherited, not new.

## What to do

- Never write a `--flag` inside an XML comment in a manifest. Describe the flag instead: "run the build again with your Pages URL as its pages argument".
- Check a manifest with a real XML parser, not a regex: `xmllint --noout manifests/manifest.xml dist/manifest.xml` (or `python3 -c "import xml.etree.ElementTree as ET; ET.parse('dist/manifest.xml')"`).
- `test/bundle.test.mjs` → `assertWellFormed()` now fails on a double hyphen inside a comment as well as on unbalanced tags. It runs on the built copy, so `dist/manifest.xml` cannot drift back.

```mermaid
flowchart LR
  A["comment: npm run build -- --pages"] --> B["XML parser"]
  B -->|"forbidden --"| C["manifest rejected<br/>add-in never loads"]
  D["assertWellFormed()<br/>comment check + tag stack"] --> E["npm test fails first"]
  F["xmllint --noout"] --> B
```
