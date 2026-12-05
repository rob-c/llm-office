---
title: "An encrypted envelope's clear part: seven meta fields, no title, no prose"
kind: "discovery"
summary: "An envelope's clear part holds only seven structural meta fields; test the claim over generated records with ct/iv/salt stripped, or random base64 gives false hits."
tags: [history, encryption, tests, privacy]
created: "2026-12-05T17:34:44.233Z"
updated: "2026-12-05T17:34:44.233Z"
---
The facet record in an encrypted conversation envelope is checked by two independent tests, and the split matters: `test/history.test.mjs` asserts the *shape* (the seven keys, the two counts), while `test/history-context-properties.test.mjs` asserts the *claim* ("no title and no prose in the clear") over generated records. Writing either one alone is a mistake — the shape can be right while a title leaks through a new field.

## What the property actually checks

- Serialise the envelope with `ct`, `iv` and `salt` removed, then assert the title and every transcript paragraph longer than 12 characters do not appear in it.
- Removing the three ciphertext fields is deliberate: a random base64 `ct` contains any short ASCII word by chance, so searching it produces false alarms. What is left is `schema`, `alg`, `kdf`, `iterations`, `meta`.
- `meta` is asserted key-by-key against the seven structural fields, so adding `title` or `prompt` to it fails immediately.

```mermaid
flowchart LR
  A["record: title + transcript"] --> B["encryptEnvelope"]
  B --> C["{ schema, alg, kdf, salt, iv, ct, meta }"]
  C --> D["strip ct, iv, salt"]
  D --> E{"title or prose<br/>in the rest?"}
  E -->|no| F["property holds"]
  E -->|yes| G["a field is leaking"]
```

## Where this bites

`compactRecord` and `encryptEnvelope` both call `normaliseRecord`, so a new field added to the record — an attachment name, a citation label — reaches the envelope without anybody deciding whether it is safe in the clear. If it must stay out, it has to be inside `ct` (i.e. not in `meta`), and the generated-record test is what notices.
