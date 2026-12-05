---
name: excel-dashboard-builder
description: Build a clean executive KPI summary sheet with live formulas, structured tables, accounting borders, charts, tab colours, and print setup.
hosts: [excel]
keywords: [dashboard, kpi, executive, summary, board, report, chart, print]
version: 1
---

# Executive Dashboard Builder

## When to use
- User asks for an executive summary, KPI dashboard, management report, or board-ready sheet.
- User wants charts, totals, clean visual formatting, and print-ready layout on top of raw data.

## Steps
1. Call `excel.list_sheets` and `excel.summarize_column` on the source data sheet first — never guess column names or ranges.
2. Add a dedicated `Summary` or `Dashboard` sheet with `excel.add_sheet` and colour-code tabs using `excel.set_tab_color` (e.g. `#10B981` for Summary, `#2563EB` for Inputs/Data).
3. Write KPI blocks and summary tables using `excel.write_range` with live formulas (`=SUM(...)`, `=AVERAGE(...)`, `=SUMIFS(...)`, `=COUNTIFS(...)`) referencing the source sheet — never hardcode derived numbers.
4. Apply hierarchy and polish:
   - Header rows: `excel.format_range` (bold, dark fill `#1E3A5F`, white text `#FFFFFF`).
   - Total rows: `excel.format_range` (bold) + `excel.set_borders` with `preset: "total"` (thin top + double bottom accounting underline).
   - Data grids: `excel.set_borders` with `preset: "grid"` and subtle `#D1D5DB` lines, plus `excel.set_number_format` (`#,##0`, `0.0%`, `$#,##0.00`).
5. Add 1–2 charts via `excel.create_chart` + `excel.configure_chart` + `excel.configure_chart_series` (distinct series colours, clean data labels with `number_format`, and trendlines where useful).
6. For Excel Tables on the dashboard, turn on structured totals with `excel.toggle_table_totals` and style with `excel.set_table_style`.
7. Finish with `excel.autofit`, `excel.freeze_panes`, and `excel.set_page_setup` (`orientation: "landscape"`, `fit_to_pages_wide: 1`) so it prints cleanly to PDF.
8. Run `excel.inspect_formulas` on the new sheet to verify zero formula errors — and if your model supports vision, call `excel.capture_range` to verify nothing is clipped (`###`) or overlapping before answering.
