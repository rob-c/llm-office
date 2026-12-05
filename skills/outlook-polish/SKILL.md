---
name: outlook-polish
description: Audit and tighten an unsent Outlook draft before sending: check missing attachments, TODOs, external recipients, tone, and conciseness.
hosts: [outlook]
version: 2
keywords: [polish, audit, draft, tone, attachments, review, concise, tighten, proofread, copy-edit, pre-send, rewrite]
---

# Outlook Draft Audit & Polish

Use this when the user asks to "polish this email", "check before sending", "make this draft more concise", "tighten the tone", or "proofread my draft".

## When to use
- The user is composing an email or calendar invite and wants a pre-send check, tone adjustment, or copy-edit.
- Before sending an external or executive message to verify no missing attachments, placeholders, or ambiguous asks remain.

## Steps
1. Run `outlook.draft_audit` and `outlook.read_draft`.
2. Report any high-severity issues first (missing attachment, unresolved TODO/placeholder, blank subject, external recipients).
3. If the user asks to polish or tighten the text, preserve the user's voice and factual commitments, lead with the ask/TL;DR, trim filler, and update with `outlook.set_body` (and `outlook.set_subject` if the subject is missing or vague).
4. Re-run `outlook.draft_audit` to confirm high-severity issues are cleared, and remind the user to review the updated draft and click Send themselves.
