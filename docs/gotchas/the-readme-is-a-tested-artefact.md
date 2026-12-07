---
title: "The README is a tested artefact, not just a document"
kind: "gotcha"
summary: "test/bundle.test.mjs reads README.md and fails if the credit line, the software license link, the exact '## Network destinations and what is unverified' heading, or any inventoried address goes missing."
tags: [readme, tests, licence, contract, gotcha]
created: "2026-12-07T01:33:55.004Z"
updated: "2026-12-07T01:33:55.004Z"
---
The README is load-bearing, not decorative: `test/bundle.test.mjs` reads it and fails the suite if it loses four things — the author credit line, a `](LICENSE)` link, a heading spelled exactly `## Network destinations and what is unverified`, and every address in `src/core/contract.js`'s `URL_INVENTORY` plus the Pages origin. Rewriting it as a landing page is possible, but only with those anchors intact.

```text
test/bundle.test.mjs:228  credits the author and links the licence
test/bundle.test.mjs:266  the '## Network destinations and what is unverified' heading exists,
                          names https://appsforoffice.microsoft.com/…/office.js, its origin,
                          https://bundle.invalid, and the Pages origin
test/bundle.test.mjs:177  FORBIDDEN: the sibling project's name and prefix, the city, the
                          university domain — scanned over every text file except the exact
                          credit string inside LICENSE and README.md
```

## Consequences for anyone editing either file

- Keep the `<picture>` lockup: the licence requires the logo in the work's README.
- Write the credit using the exact author name and email string from `LICENSE`; the test strips that literal string before scanning, so a differently-spaced variant is a failure.
- A new `.md` at the root is scanned too, so the same forbidden words apply to `ARCHITECTURE.md`.
- `npm test` is the only check that proves a README edit is safe; run it before committing one.
