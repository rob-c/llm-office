---
name: excel-to-word-report
description: Turn the open workbook into a Word report or a PowerPoint deck, with every number traced back to a cell.
hosts: [excel, word, powerpoint]
keywords: ["report", "board pack", "write up", "word document", "memo", "committee", "from the workbook", "from the spreadsheet", "figures from", "from the figures", "figures in the workbook", "numbers from the workbook", "into a document"]
version: 1
---

# From workbook to document

Use this when the person asks for "a report from this model", "a board pack", "put these
numbers in a document", "summarise this workbook in Word", or when a document and a
workbook are both open and the request is about both.

Numbers copied by hand are how reports go wrong. Every figure in the output must have
come from a cell you read in this session, and the person must be able to point at the
cell it came from.

## 1. Establish both documents

1. If a workspace is open with more than one document, say which ones you can see and
   which host you are about to write in.
2. If nothing is open but a workbook, ask the person to open Word or PowerPoint and start
   the pane there — a pane in Excel cannot write into a Word document.
3. Never invent a figure to fill a gap in the document. Leave a placeholder in square
   brackets, name what is missing, and stop.

## 2. Read before you write

1. `excel.list_sheets` and `excel.list_named_ranges`. Named ranges are the only cell
   references you may quote in the output: `Tax Rate`, not `Inputs!$B$7`.
2. For each figure you intend to use, `excel.read_range` with formulas so you know
   whether the cell is a value or a calculation.
3. Note the sheet name and cell of each figure as you go. You will need them for the
   provenance list, and guessing afterwards is how a report cites the wrong cell.

## 3. Choose the shape before writing anything

Offer these, and pick the second if the person has no preference:

**A. Short memo** — one page: what the model says, three or four numbers, one table.
**B. Headline-and-appendix report** — a one-page summary, then one section per sheet that
the readers will ask about, then an appendix listing every figure with its cell.
**C. Deck** — eight slides at most: title, the question, the answer, three supporting
charts or tables, risks, next steps. Use the `ppt-deck-outline` skill for the outline.

## 4. Write it in the other host

1. Build the document in a small number of changes, in this order: headings, then prose,
   then tables. A person reviewing cards one at a time can follow that order.
2. Use `word.insert_text` for the prose and `word.apply_style` to make a line a heading
   (`Heading 1`, `Heading 2`) — a heading is a paragraph with a style, not a different
   verb. Put a table in with `word.insert_table` using the values you already read, and
   `ppt.add_slide` with a title and bullets for a deck.
3. Round for the reader: 3.0% not 2.9999999%, 1.2m not 1,234,567.89 — but say what the
   rounded figure was, in the appendix.
4. Never restate a formula's result as if it were an input. "Tax at 20% on £4.2m gives
   £840k (Model!B12)" is a claim about a cell; "Tax is £840k" is not.

## 5. Close with provenance

End the document with a list of the figures used, one per line:

```
£840k — tax charge — Model!B12
3.0% — growth assumption — Inputs!C4
```

If a number has no cell behind it, it does not go in the report. This is the difference
between a report and a plausible-looking document.

## Never

- Never type a figure you did not read from a cell in this session; leave `[missing: …]`.
- Never write into Word or PowerPoint from a pane open in Excel — ask for the other pane.
- Never round a number without keeping the exact value in the provenance list.
