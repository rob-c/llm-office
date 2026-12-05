---
name: word-redline-summary
description: Summarise a document's tracked changes and say which are worth pushing back on.
hosts: [word]
keywords: ["redline", "tracked changes", "track changes", "revisions", "revision", "markup", "what changed", "push back", "changes from", "their changes", "summarize tracked changes", "review matrix", "reviewer comments"]
version: 2
---

# Summarising a redline

Use this when the user asks "what changed", "summarise the redlines", "what did the other
side do", or is reviewing a document with tracked changes.

## 1. Read before you judge

1. Call `word.review_matrix` first to retrieve every open/resolved comment AND every tracked
   change (inserts, deletes, authors, dates) in a single pass.
2. Call `word.read_paragraphs` (or `word.read_section`) around substantive edits so you have
   the full clause context and clickable citations `[¶N]`.
3. If this version of Word cannot list revisions, say so and fall back to `word.get_ooxml`
   on the selection the user cares about.

## 2. Classify every change

- **Substantive**: a number, date, obligation, party, scope or definition changed.
- **Wording**: same meaning, different words.
- **Formatting/numbering**: no change in meaning.
- **Deletion with no replacement**: always substantive — say what disappeared.

## 3. Say what to push back on, and why

For each substantive change, one line:

```
¶14  “90 days” → “30 days”      push back: breaks the retention policy in ¶3
¶22  new sub-clause (c)         accept: matches the comment from the other side
```

Never invent a legal conclusion. "This breaches the policy" is only allowed if the
document itself states the policy.

## 4. Offer the reply, do not write it

Propose a comment reply per item (`word.reply_comment`) as **one changeset** so the user
reviews the wording before it lands in their document.

## Rules

- If the document has no tracked changes, say so rather than summarising the text.
- Do not accept or reject a revision unless the user asks for that revision by name
  (`word.accept_tracked_changes` / `word.reject_tracked_changes` exist for when they do);
  summarising a redline is never a reason to change it.
- Do not summarise changes you could not read; list them as "not inspected".
