---
name: word-layout-polish
description: Prepare a Word document for publication or PDF export with clean page setup, margins, running headers/footers, page numbers, section breaks, and visual page verification.
hosts: [word]
keywords: ["page layout", "headers and footers", "page numbers", "margins", "page setup", "print ready", "pdf layout", "section break", "table of contents", "page break"]
version: 1
---

# Word Page Layout & Publication Polish

Use this when the user asks to "fix headers and footers", "set up margins and page numbers", "make this Word doc print-ready", "format the page layout for PDF", or "add a table of contents and clean page breaks".

## When to use
- Preparing a report, proposal, policy, or manuscript for print or PDF export.
- Standardizing page orientation, margins, running headers/footers, dynamic fields (page numbers, date, TOC), and clean chapter/section breaks.

## 1. Inspect current layout & structure (read-only)
1. Call `word.read_document_stats`, `word.snapshot`, `word.read_headers_footers`, `word.read_fields`, and `word.list_bookmarks`.
2. Call `word.document_audit` to flag orphan headings, inconsistent heading hierarchy, TODO placeholders, or formatting drift.

## 2. Apply clean layout standards
1. **Page setup**: Call `word.set_page_setup` for consistent margins (typically 1 inch / 72 pt, or 0.75 inch for compact executive briefs), paper size, and orientation.
2. **Running headers & footers**: Update with `word.update_headers_footers` — concise document title in the header, confidentiality/version + page numbering in the footer (`different_first_page: true` when there is a cover page).
3. **Dynamic fields & TOC**: Insert live Word fields (`word.insert_field`) for page numbers/dates and `word.insert_toc` for a Table of Contents rather than typing hardcoded page numbers.
4. **Structural breaks**: Place `word.insert_page_break` before major top-level sections (or `word.insert_section_break` when switching orientation for wide landscape tables). Never fake page breaks with stacks of blank paragraphs.
5. **Typography & spacing**: Standardize heading hierarchy via `word.set_style_format` and body spacing via `word.format_paragraph` where needed.

## 3. Visual & structural verification
1. Re-run `word.document_audit` and `word.read_headers_footers` to verify no placeholders remain.
2. Call `word.capture_page` (when vision is available) on the title page and key body pages to check margins, header/footer clearance, and awkward page splits.
3. Summarize every layout change made and remind the user to update dynamic TOC fields in Word (`F9` / Update Field) before exporting to PDF.
