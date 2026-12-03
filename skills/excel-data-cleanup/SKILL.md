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

1. `excel.snapshot`, then `excel.read_range` on the used range with formulas. You are
   looking for: numbers stored as text, dates stored as text, leading and trailing spaces,
   merged cells, blank rows inside the data, a header row that is not row 1.
2. `excel.read_workbook_stats` and `excel.find_errors` — an `#N/A` column tells you the
   import was joined to something, which is a different problem from dirt.
3. Say what you found in one sentence before proposing anything: "Column D is text that
   looks like dates (2 431 rows), and there are 118 duplicate invoice numbers."

## 2. Copy first, always

1. `excel.duplicate_sheet` the data sheet, named `Raw (untouched)`.
2. Do the work on the copy, or on a new sheet built with `excel.write_formulas`. Never
   overwrite the sheet the person pasted into.

## 3. Fix in this order

1. **Structure** — `excel.insert_rows` to give the header a row of its own, `excel.filter`
   to hide blanks rather than deleting them, `excel.create_table` so later steps have
   names to work with.
2. **Text** — `excel.write_formulas` with `=TRIM(...)` into a helper column, then
   `excel.write_range` to replace the original values with the trimmed ones once the
   person has seen the count.
3. **Types** — `excel.set_number_format` on a column of numbers stored as text, after
   `excel.write_formulas` with `=VALUE(...)` has shown which rows would fail.
4. **Dates** — never guess day-first versus month-first. Show both readings with
   `excel.write_formulas` and ask, unless every value is unambiguous.
5. **Duplicates** — a helper column with `=COUNTIF($A$2:A2,A2)>1` through
   `excel.write_formulas`, `excel.sort_range` to bring them together, and tell the person
   the count. Do **not** delete rows: hide them with `excel.filter`, or copy the survivors
   to a new sheet.

## 4. Guard the result so it does not come back

1. `excel.conditional_format` to mark any cell still stored as text in a numeric column.
2. `excel.data_validation` on the columns that must be dates or whole numbers.
3. `excel.freeze_panes` and `excel.autofit` so the sheet is usable when they open it.

## Never

- Never delete a row without naming it, and never delete rows to "tidy up" — hiding is
  reversible, deleting is not.
- Never rewrite a value you have not shown the person first.
- Never assume a column header means what it says: a column called `Amount` can hold text.
