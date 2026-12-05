---
name: word-plain-english
description: Rewrite a section in plain English without losing styles, numbering or tracked changes.
hosts: [word]
keywords: ["plain english", "plainer", "simplify", "simpler", "clearer", "readable", "readability", "easier to read", "jargon", "sentences", "too long", "wording", "rewrite"]
version: 1
---

# Rewriting a section in plain English

Use this when the user says "make this readable", "plain English", "shorter",
"less jargon", or points at a paragraph and asks for a rewrite.

## 1. Read before you rewrite

1. `word.read_selection`. If nothing is selected, `word.snapshot` and ask which
   section — then read the whole section cleanly in one call with `word.read_section`.
2. `word.list_styles` if the document has custom styles; you need to preserve them,
   and you cannot guess a style name.

## 2. Rules for the rewrite

- **Keep the meaning.** Plain English is shorter sentences and fewer nominalisations
  ("the implementation of" → "we"), not fewer facts.
- **Keep the structure.** Same number of paragraphs unless the user asked for fewer;
  a merged paragraph loses its heading association in many templates.
- **Surgical tracked edits.** When Track Changes is on (or for targeted phrase tightening),
  prefer `word.apply_redline_diff` over `word.replace_paragraph` so Word records minimal
  word-by-word insertions/deletions instead of striking out the entire paragraph.
- **Keep the style.** When replacing a full paragraph, use `word.replace_paragraph` with
  `keep_style: true` (the default). If the paragraph is a list item, keep it a list item.
- **Do not add content.** No new claims, dates, names or commitments.
- **One paragraph, one idea.** Split at 25–30 words. Prefer active voice. Define an
  acronym on first use only.

## 3. Tracked changes

If the session has "track my edits" on, or the user asks for tracked changes:

1. `word.set_track_changes {mode: "trackAll"}`.
2. Do the rewrites.
3. Turn tracking back off if it was off (the app does this for you, but check).

Then say: the edits are revisions in Word's Review pane and can be rejected
individually. That is the undo.

## 4. Report

- Which paragraphs changed, by number and first few words: `¶14 “Data retention…”`.
- A one-line summary of the *kind* of change ("split long sentences", "removed
  passive voice", "replaced jargon").
- Anything you deliberately did not change, and why (e.g. a quoted regulation).

## Rules

- Never rewrite a quoted legal provision, a defined term, or a cross-reference.
- Never change a number, a date, or a name.
- If a paragraph is already plain, say so rather than churning it.
