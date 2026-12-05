---
name: excel-publish-prep
description: Finalize a workbook before sharing externally: zero errors, clear hidden filters, hide working sheets, optional freeze to values, print setup, and visual check.
hosts: [excel]
keywords: ["publish", "share externally", "client ready", "finalise", "finalize", "before sending", "ready to send", "print ready", "pdf ready", "freeze values", "hide working"]
version: 1
---

# Workbook Publish & Share Prep

Use this when the user says "get this ready to send", "make this client-ready", "prepare for PDF/print", or "finalise before sharing".

## When to use
- Preparing a print-ready financial model, report, or dashboard for external recipients, PDF export, or board distribution.

## Steps
1. Run a full health sweep first: `excel.dependency_map`, `excel.find_errors`, and `excel.inspect_formulas` on every recipient-facing sheet. Fix or report every `#REF!`, `#DIV/0!`, `#N/A`, volatile formula, or external workbook link before proceeding.
2. Check `excel.list_filters` on each sheet so stale hidden rows are not accidentally distributed.
3. Ask the user (`meta.ask_person`) before any irreversible or structural publish step:
   - Which working/scratch sheets should be hidden with `excel.set_sheet_visibility` (`Hidden` or `VeryHidden`)?
   - Should any ranges be frozen to static values with `excel.convert_to_values` (fully undoable)?
4. Polish presentation on every visible output sheet:
   - `excel.autofit` (eliminate `###` truncation), `excel.freeze_panes`, and `excel.set_borders` / `excel.set_number_format` where rough.
   - `excel.set_page_setup` (`orientation: "landscape"`, `fit_to_pages_wide: 1`) for clean PDF printing.
   - Colour-code sheet tabs consistently with `excel.set_tab_color`.
5. If your model supports vision, call `excel.capture_range` on the main output sheet to verify clean visual alignment and zero clipping.

## Never
- Never freeze formulas with `excel.convert_to_values` without explicit user approval.
- Never hide or delete sheets without naming them first.
