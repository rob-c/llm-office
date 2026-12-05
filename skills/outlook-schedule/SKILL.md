---
name: outlook-schedule
description: Extract proposed times, timezone, attendees, and agenda from an email thread and open a pre-filled calendar meeting draft for human review.
hosts: [outlook]
keywords: ["schedule", "meeting", "calendar", "invite", "book a call", "follow-up meeting", "calendar invite", "set up a call"]
version: 2
---

# Outlook Schedule Follow-Up

Use this when the user asks to "schedule a follow-up meeting", "turn this email into a calendar invite", "book a call with the team", or "set up a review meeting from this thread".

## When to use
- An email thread discusses booking a call, review, or follow-up meeting and the user wants a pre-filled calendar invite draft ready to review.

## 1. Extract every scheduling detail first
1. Call `outlook.snapshot` and `outlook.read_message` (or `outlook.read_appointment` if rescheduling an existing meeting).
2. Extract:
   - **Subject**: concise and action-oriented (e.g. `Q2 Budget Variance Review`).
   - **Attendees**: separate `required_attendees` vs `optional_attendees` using exact email addresses from the thread (never guess addresses).
   - **Start & End**: exact ISO 8601 timestamps with timezone offset (`YYYY-MM-DDTHH:MM:SS±HH:MM`). If the thread mentions a day/time without a timezone or leaves duration unspecified, default duration to 30 minutes and state your timezone assumption explicitly.
   - **Location / call link**: carry over any room or meeting link noted in the thread.

## 2. Draft a focused agenda
Write a crisp 3–5 bullet agenda inside `body`:
- **Goal** (1 sentence)
- **Agenda items** (with suggested minutes per topic)
- **Pre-read / prep** (linking any attachment or open question from the thread)

## 3. Create the meeting draft (draft-only)
1. Call `outlook.create_meeting_draft` with `subject`, `start`, `end`, `required_attendees`, optional `optional_attendees`, `location`, and `body`.
2. Summarize the draft details clearly (date, time, timezone, attendees, agenda) and confirm the calendar invite is open as an **unsent draft** for the user to inspect and click Send.

## Never
- Never claim the meeting invite was sent.
- Never fabricate attendee email addresses that were not present in the message or given by the user.
