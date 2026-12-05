// The Outlook verbs of the action catalogue (core/verbs.js says what an entry is).
//
// Deliberately draft-only and human-in-the-loop: there is NO send verb. Every mutating
// action either tags categories, edits an unsent compose draft, or opens a pre-filled
// reply/calendar compose window for the human to review and send.

import { def, RISK, clip } from "../../core/verbs.js";

// ───────────────────────────────────────────────────────────── Outlook

def("outlook", "snapshot", {
  risk: RISK.READ,
  description: "Summary of the open Outlook email or calendar appointment: mode (read or compose), item type, subject, sender/organizer, recipients, time, attachment count, and body preview.",
  parameters: {},
  preview: () => "Read Outlook item overview",
});

def("outlook", "read_message", {
  risk: RISK.READ,
  description: "Read the open email's headers (subject, from, to, cc, date, conversationId) and plain-text body.",
  parameters: {
    max_chars: { type: "integer", description: "Maximum body characters to return. Default 8000." },
  },
  preview: () => "Read email headers and body",
});

def("outlook", "read_appointment", {
  risk: RISK.READ,
  description: "Read the open calendar appointment's details: subject, organizer, required/optional attendees, start/end time, location, and body.",
  parameters: {
    max_chars: { type: "integer", description: "Maximum body characters to return. Default 8000." },
  },
  preview: () => "Read calendar appointment details",
});

def("outlook", "list_attachments", {
  risk: RISK.READ,
  description: "List attachments on the open email or appointment (id, name, size in bytes, MIME type, inline flag).",
  parameters: {},
  preview: () => "List item attachments",
});

def("outlook", "read_attachment", {
  risk: RISK.READ,
  requires: { set: "Mailbox", version: "1.8" },
  description: "Read a plain-text, CSV, JSON, or Markdown attachment's contents by attachment id or file name.",
  parameters: {
    id: { type: "string", description: "Attachment id from list_attachments." },
    name: { type: "string", description: "Or exact attachment filename." },
  },
  preview: (a) => `Read attachment “${clip(a.name || a.id, 30)}”`,
});

def("outlook", "get_categories", {
  risk: RISK.READ,
  requires: { set: "Mailbox", version: "1.8" },
  description: "List Outlook colour categories currently assigned to the open email or appointment.",
  parameters: {},
  preview: () => "Read assigned categories",
});

def("outlook", "set_categories", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "Mailbox", version: "1.8" },
  description: "Add or remove Outlook triage categories on the open email or appointment (e.g. 'Action Required', 'Waiting').",
  parameters: {
    add: { type: "array", items: { type: "string" }, description: "Category names to add." },
    remove: { type: "array", items: { type: "string" }, description: "Category names to remove." },
  },
  preview: (a) => {
    const parts = [];
    if (a.add?.length) parts.push(`add ${a.add.join(", ")}`);
    if (a.remove?.length) parts.push(`remove ${a.remove.join(", ")}`);
    return `Update categories (${parts.join("; ") || "none"})`;
  },
});

def("outlook", "open_reply_draft", {
  risk: RISK.ADDITIVE,
  reversible: false,
  description: "Open a pre-filled Reply or Reply All compose window for human review. Never sends automatically.",
  parameters: {
    body: { type: "string", description: "Draft reply body (plain text or clean HTML)." },
    reply_all: { type: "boolean", description: "Reply to all recipients. Default false." },
    html: { type: "boolean", description: "Treat body as HTML. Default false." },
  },
  required: ["body"],
  preview: (a) => `Open ${a.reply_all ? "Reply All" : "Reply"} draft: “${clip(a.body, 40)}”`,
});

def("outlook", "create_meeting_draft", {
  risk: RISK.ADDITIVE,
  reversible: false,
  description: "Open a pre-filled Outlook calendar meeting invite window with subject, times, attendees, location, and agenda for human review. Never sends automatically.",
  parameters: {
    subject: { type: "string", description: "Meeting subject." },
    start: { type: "string", description: "ISO 8601 start date/time, e.g. '2026-12-05T14:00:00Z'." },
    end: { type: "string", description: "ISO 8601 end date/time, e.g. '2026-12-05T14:30:00Z'." },
    location: { type: "string" },
    required_attendees: { type: "array", items: { type: "string" }, description: "Email addresses of required attendees." },
    optional_attendees: { type: "array", items: { type: "string" }, description: "Email addresses of optional attendees." },
    body: { type: "string", description: "Meeting agenda / notes." },
  },
  required: ["subject"],
  preview: (a) => `Open calendar invite draft “${clip(a.subject, 40)}”`,
});

def("outlook", "read_draft", {
  risk: RISK.READ,
  description: "Read the open compose draft's subject, recipients/attendees, start/end/location (for calendar drafts), and body.",
  parameters: {
    max_chars: { type: "integer", description: "Maximum body characters. Default 8000." },
  },
  preview: () => "Read current compose draft",
});

def("outlook", "set_subject", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Set the subject line of the open compose email or calendar invite draft.",
  parameters: {
    subject: { type: "string" },
  },
  required: ["subject"],
  preview: (a) => `Set subject to “${clip(a.subject, 45)}”`,
});

def("outlook", "set_body", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Replace or prepend text/HTML into the open compose email or calendar draft body. Never sends.",
  parameters: {
    body: { type: "string" },
    mode: { type: "string", enum: ["replace", "prepend"], description: "Default 'replace'." },
    html: { type: "boolean", description: "Treat body as HTML. Default false." },
  },
  required: ["body"],
  preview: (a) => `${a.mode === "prepend" ? "Prepend to" : "Set"} draft body: “${clip(a.body, 40)}”`,
});

def("outlook", "insert_at_cursor", {
  risk: RISK.ADDITIVE,
  reversible: false,
  description: "Insert text or clean HTML at the current cursor position in the open compose draft.",
  parameters: {
    text: { type: "string" },
    html: { type: "boolean", description: "Treat text as HTML. Default false." },
  },
  required: ["text"],
  preview: (a) => `Insert “${clip(a.text, 40)}” at cursor`,
});

def("outlook", "add_recipients", {
  risk: RISK.ADDITIVE,
  reversible: false,
  description: "Add email addresses to To/CC (for email drafts) or required/optional attendees (for calendar drafts).",
  parameters: {
    to: { type: "array", items: { type: "string" }, description: "To recipients (or required attendees on an appointment)." },
    cc: { type: "array", items: { type: "string" }, description: "CC recipients (or optional attendees on an appointment)." },
  },
  preview: (a) => `Add ${(a.to?.length ?? 0) + (a.cc?.length ?? 0)} recipient(s) to draft`,
});

def("outlook", "set_meeting_details", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Update start time, end time, and/or location on an open calendar appointment compose draft.",
  parameters: {
    start: { type: "string", description: "ISO 8601 start date/time." },
    end: { type: "string", description: "ISO 8601 end date/time." },
    location: { type: "string" },
  },
  preview: (a) => `Update meeting draft${a.location ? ` (${clip(a.location, 25)})` : ""}`,
});

def("outlook", "draft_audit", {
  risk: RISK.READ,
  description:
    "Pre-send safety & quality audit on the open compose draft: flags mentions of 'attached' with 0 attachments, leftover TODO/TBD/[INSERT] placeholders, missing or overly long subject, external recipient domains, and word count.",
  parameters: {},
  preview: () => "Audit compose draft before sending",
});
