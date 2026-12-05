---
name: word-academic-polish
description: Audit a Word report or paper for heading hierarchy, placeholders, long sentences, footnotes, table styling, and table of contents.
hosts: [word]
keywords: [paper, thesis, report, academic, polish, footnotes, headings, toc, audit, formatting]
version: 1
---

# Word Report & Academic Polish

## When to use
- User asks to polish, format, audit, or prepare a report, paper, thesis, or formal document for submission.
- User wants consistent heading styles, clean tables, footnotes, bookmarks, or a table of contents.

## Steps
1. Call `word.document_audit`, `word.read_properties`, and `word.snapshot` first to inspect heading skips, placeholders (`TODO`/`TBD`), empty paragraphs, open comments, pending tracked changes, document metadata, and overly long sentences in one pass.
2. Call `word.list_styles` and `word.read_tables` if the document has headings or tables.
3. Fix structural issues first:
   - Unify heading typography across the whole document in one shot with `word.set_style_format` on `Heading 1`, `Heading 2`, `Title`.
   - Style tables cleanly with `word.style_table` (`header_fill`, `header_text_color`, `band_fill`), and use `word.add_table_column` / `word.merge_table_cells` where structure needs repair.
   - Add citations/notes with `word.add_footnote` or `word.add_endnote`, and section anchors with `word.add_bookmark`.
   - Update title/author/keywords metadata with `word.set_properties` and add a table of contents with `word.insert_toc` if requested.
4. Preserve the author's voice: tighten sentences over 45 words using `word.apply_redline_diff` (when Track Changes is on) or `word.replace_paragraph` (`keep_style: true`).
5. Cite every paragraph you inspected or changed as `[¶N]`.
