---
title: "A URL inventory entry ships its own address into the page"
kind: "gotcha"
summary: "src/core/contract.js is bundled into the shipped page, so a URL_INVENTORY entry for something you no longer build puts that address into dist/index.html and makes the contract self-fulfilling."
tags: [network-contract, bundle, csp, build, tests]
created: "2026-12-03T00:41:17.700Z"
updated: "2026-12-03T00:41:17.700Z"
---
`src/core/contract.js` is bundled into the one script in `dist/index.html`, so the words of `URL_INVENTORY` — url and `why` string alike — end up in the shipped page. A stale entry therefore *creates* the address it documents, and the "EVERY ABSOLUTE ADDRESS IN THE BUILT PAGE" list stays true about a page it just polluted.

```mermaid
flowchart LR
  A["src/core/contract.js<br/>URL_INVENTORY entry"] -->|bundled by scripts/build.mjs| B["dist/index.html<br/>inline script"]
  B -->|"rg hs?://..."| C{"address a test can find"}
  C -->|no entry for it| D["test fails: unexplained"]
  C -->|"stale entry (SVG namespace)"| E["entry put it there<br/>claim self-fulfilling"]
  A -->|contractText| F["dist/network-contract.txt"]
  F -->|"names only the inventory"| C
```

## What to do

- Before adding an inventory entry, prove the address is in the page for a reason other than the entry: `npm run build` then `rg -o 'https?://[^\s"<>)]+' dist/index.html | sort -u`.
- `test/bundle.test.mjs` → "network-contract.txt names the destinations, and only destinations; the README section names them too" guards the file: a stale entry's own address (`www.w3.org`) fails there, and so does any address outside `URL_INVENTORY`. The page side is the test above it, "the page contains no address but the ones in the inventory".
- The contract file is a list of **destinations**. The Pages URL the build was given and the `connect-src` sources are described in it in words, never printed as addresses: they are where the file came from and what the policy permits, and naming them as addresses is the same self-fulfilling mistake one level up. `contractText()` therefore takes only `officeJs`.
