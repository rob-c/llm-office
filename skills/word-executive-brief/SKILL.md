---
name: word-executive-brief
description: Distill a long Word report (or pasted Excel/email handoff) into a crisp 1-page executive summary with styled KPI table, clear headings, and citations.
hosts: [word]
keywords: ["executive brief", "executive summary", "exec summary", "one pager", "1-pager", "tldr", "management summary", "briefing", "distill", "board memo"]
version: 1
---

# Word Executive Brief

Use this when the user asks for an "executive summary", "one-pager", "board memo", or pastes an Excel/Outlook handoff to turn into a polished Word brief.

## When to use
- Adding an executive summary at the top of a long Word document, or converting notes/Excel handoff tables into a clean 1-page management brief.

## Steps
1. If summarizing an existing Word document, call `word.snapshot` first and read key sections cleanly via `word.read_section` (never dump the entire document body blindly).
2. Structure the brief for 60-second executive scanning:
   - **Title & bottom line** (1–2 sentences answering "so what?").
   - **Key metrics / comparison table** (`word.insert_table` + `word.style_table` with dark header fill `#1E3A5F`, white bold header text, and subtle `#F8FAFC` zebra banding).
   - **3–5 headline findings or recommendations** (bold lead-in phrase + 1 concise sentence each).
   - **Decisions needed & next steps** (owner + target date).
3. Insert headings cleanly with `word.insert_heading` (`level: 1` / `level: 2`), and keep body copy tight using `word.insert_list` for bulleted actions.
4. Update document metadata with `word.set_properties` if creating a new standalone brief.
5. Run `word.document_audit` at the end to verify clean heading hierarchy and zero placeholders, citing source sections as `[¶N]`.

## Never
- Never invent numbers or soften caveats that appear in the underlying report.
- Never exceed one page for an executive summary unless the user asks for a full report.
