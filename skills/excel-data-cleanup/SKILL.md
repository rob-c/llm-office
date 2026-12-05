---
name: excel-data-cleanup
description: Tidy a messy imported sheet — duplicates, stray spaces, wrong types, broken dates — without losing a single row.
hosts: [excel]
keywords: ["clean", "clean up", "cleanup", "tidy", "messy", "mess", "duplicate", "dedupe", "stray spaces", "spaces", "trim", "csv", "import", "export", "pasted", "stored as text", "dates as text", "came in as text"]
version: 1
---

# Cleaning an imported sheet

Use this when the person pastes in a CSV, imports a report, or says "this data is a mess",
"fix the dates", "there are duplicates", "why won't the numbers add up".

Cleaning is destructive if it is done carelessly. The rule for this whole skill: **the
original data stays, and every row you drop can be named.**

## 1. Look before touching

1. `excel.snapshot` and `excel.summarize_column` on the used range — this immediately reveals
   missing counts, text-stored numbers, and dominant values without dumping hundreds of rows.
2. `excel.read_range` on a sample window (`A1:Z30`, `include_formulas: true`), `excel.find_errors`,
   and `excel.list_filters` so you spot active filters, merged cells, or `#N/A` join errors.
3. Say what you found in one sentence before proposing anything: "Column D has 2,431 text-stored
   currency values, and there are 118 duplicate invoice rows."

## 2. Copy first, always

1. `excel.duplicate_sheet` the data sheet, named `Raw (untouched)`.
2. Do the work on the copy, or on a new sheet. Never overwrite the raw sheet without a backup.

## 3. Fix in this order

1. **Structure** — `excel.insert_rows` to give the header a row of its own, `excel.create_table`
   so columns are named, and `excel.set_table_style` for readability.
2. **Whitespace & text-stored numbers (one atomic pass)** — use `excel.clean_range`
   (`trim: true`, `coerce_numbers: true`, optional `text_case`) on the data block. It preserves
   every formula cell and is fully reversible via Undo.
3. **Dates** — never guess day-first versus month-first. Show both readings in a helper column
   with `excel.write_formulas` and ask (`meta.ask_person`) unless unambiguous.
4. **Duplicates** — identify exact duplicate counts first; use `excel.remove_duplicates` ONLY
   on the copied sheet (never on `Raw (untouched)`), or flag them with `excel.conditional_format`
   (`rule: "duplicates"`) if the user prefers to review before removing.

## 4. Verify & guard the result

1. Re-run `excel.summarize_column` and `excel.inspect_formulas` to confirm zero errors and clean types.
2. Apply `excel.data_validation` on key columns, plus `excel.freeze_panes` and `excel.autofit`.

## Never

- Never delete a row without naming it, and never delete rows to "tidy up" — hiding is
  reversible, deleting is not.
- Never rewrite a value you have not shown the person first.
- Never assume a column header means what it says: a column called `Amount` can hold text.
