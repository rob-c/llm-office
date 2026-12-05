---
name: word-template-fill
description: Populate a structured Word contract, letter, or form template using native Content Controls and placeholder audit without disturbing surrounding formatting.
hosts: [word]
keywords: ["template", "fill template", "fill form", "content control", "content controls", "contract fields", "boilerplate", "mail merge", "populate fields", "placeholders"]
version: 1
---

# Word Template & Form Filling

Use this when the user asks to "fill out this template", "populate the contract fields", "replace all placeholders", or "complete this form".

## When to use
- Populating a reusable Word contract, grant form, SOW, or letter containing Content Controls or bracketed placeholders (`[CLIENT]`, `[DATE]`, `TBD`).

## Steps
1. Call `word.list_content_controls` and `word.document_audit` first to inventory every tagged Content Control AND every remaining plaintext placeholder (`TODO`, `TBD`, `[INSERT...]`).
2. Compare the discovered fields against the facts the user provided. If any required field is missing or ambiguous (e.g., effective date, party legal name, governing law), ask once with `meta.ask_person` rather than inventing values.
3. Fill all tagged fields in one atomic call with `word.fill_content_controls` (`values: { TagName: "Value" }`) — this preserves every surrounding font, style, and table border and supports 1-click Undo.
4. For any untagged bracketed placeholders outside Content Controls, replace them surgically using `word.apply_redline_diff` (if Track Changes is enabled) or `word.search_replace`.
5. Update document metadata (`title`, `author`, `subject`) with `word.set_properties` if appropriate.
6. Re-run `word.document_audit` to confirm zero leftover `TODO`/`TBD`/`[INSERT]` tokens and report every filled field with clickable citations `[¶N]`.

## Never
- Never invent names, dates, amounts, or legal terms that the user did not supply.
- Never overwrite static boilerplate clauses when only template fields were requested.
