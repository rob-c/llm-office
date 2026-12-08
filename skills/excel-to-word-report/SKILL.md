---
name: excel-to-word-report
description: Build a traced Word report, executive memo, or PowerPoint deck from verified spreadsheet figures — or prepare a cross-app handoff brief with exact cell provenance.
hosts: [excel, word, powerpoint]
keywords: ["report", "word report", "into word", "export to word", "handoff", "board pack", "write up", "word document", "memo", "committee", "from the workbook", "from the spreadsheet", "figures from", "from the figures", "figures in the workbook", "numbers from the workbook", "into a document"]
version: 2
---

# From Workbook to Report / Deck (Cross-App Handoff)

Use this when the user asks for "a report from this model", "turn this spreadsheet summary into a Word report", "a board pack", "put these numbers in a document", "summarise this workbook in Word", or wants a cross-app handoff from Excel into Word or PowerPoint.

Every number in the output must come from a cell read in this session or pasted via a cross-app handoff brief, with exact cell provenance.

## 1. Check which host is open
- **In Excel**: You cannot write directly into Word or PowerPoint from Excel. Read and verify every figure first, then output a structured **Cross-App Handoff Brief** (headline narrative, key tables, exact `[Sheet!Cell]` provenance list) so the user can click **Handoff → Word** or **Handoff → PowerPoint** in the pane toolbar and paste it straight in.
- **In Word or PowerPoint**: Build the document or deck directly from the verified figures provided in the conversation/handoff brief. Never invent missing figures — leave `[missing: …]` and flag it.

## 2. Read & verify before writing (Excel)
1. Call `excel.list_sheets`, `excel.list_named_ranges`, and `excel.dependency_map` to locate headline outputs and named drivers.
2. Call `excel.summarize_column` on raw data tables and `excel.read_range` (with formulas) on summary blocks so you know which figures are inputs vs derived calculations.
3. Run `excel.find_errors` — never carry an unflagged `#REF!`, `#DIV/0!`, or `#N/A` into a board report.

## 3. Choose the target shape (default to B if unspecified)
- **A. One-page executive memo**: Bottom line, 3–4 headline numbers, one summary table, risks, next steps.
- **B. Headline-and-appendix report**: Executive summary, one section per key sheet, and a full provenance appendix mapping every cited number to its cell.
- **C. Board deck (≤ 8 slides)**: Title, executive answer, KPI cards, 2–3 supporting tables/charts, risks, next steps.

## 4. Build cleanly in Word or PowerPoint
- **Word**: Use `word.insert_heading` for structure, `word.append_paragraphs` (or `word.insert_text`) for tight prose, and `word.insert_table` + `word.style_table` for data tables. Run `word.document_audit` at the end.
- **PowerPoint**: Check `ppt.read_theme` and `ppt.list_layouts`, build KPI highlights with `ppt.add_card_grid` and supporting slides with `ppt.add_slide` + `ppt.add_table` / `ppt.add_chart`, then run `ppt.deck_audit` and `ppt.capture_slide`.
- Round display numbers cleanly (`3.0%`, `$1.2M`) while recording exact unrounded values and cell references (`[Model!B12]`) in the provenance section.

## Never
- Never fabricate or interpolate a figure not read from a cell or user handoff.
- Never present a formula output as if it were a hardcoded assumption — distinguish assumptions from derived results.
