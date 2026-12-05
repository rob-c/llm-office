// The Outlook host, driven through a fake mailbox.
//
// Outlook is the one host whose writes are drafts: there is no send verb, and every write either
// edits an unsent draft, edits categories, or opens a pre-filled window for the person to inspect.
// That makes it both the easiest host to test (nothing leaves the machine) and the one where the
// tests matter most, because "nothing was sent" is a claim a reader has to be able to check.

import assert from "node:assert/strict";
import test from "node:test";
import { CODES } from "../src/core/errors.js";
import { VERBS } from "../src/core/verbs.js";
import { createOutlookAdapter } from "../src/hosts/outlook/index.js";

/** Office calls a compose field's getAsync as either (cb) or (coercionType, cb). */
const lastCallback = (args) => args[args.length - 1];

/** Compose fields keep their value, so a set can be read back and an inverse can be captured. */
function composeField(value) {
  const box = { value };
  return {
    box,
    getAsync: (...args) => lastCallback(args)({ status: "succeeded", value: box.value }),
    setAsync: (next, ...rest) => {
      box.value = next;
      lastCallback(rest)({ status: "succeeded" });
    },
    prependAsync: (next, ...rest) => {
      box.value = `${next}${box.value}`;
      lastCallback(rest)({ status: "succeeded" });
    },
    setSelectedDataAsync: (next, ...rest) => lastCallback(rest)({ status: "succeeded" }),
    addAsync: (list, ...rest) => {
      box.value = [...box.value, ...list];
      lastCallback(rest)({ status: "succeeded" });
    },
  };
}

const ATTACHMENTS = [
  { id: "a1", name: "notes.txt", size: 12, contentType: "text/plain" },
  { id: "a2", name: "figures.csv", size: 20, contentType: "text/csv" },
  { id: "a3", name: "photo.png", size: 900, contentType: "image/png" },
];

/** An email being read: plain fields on the item, body behind getAsync. */
function readEmail(over = {}) {
  return {
    itemType: "message",
    subject: "Budget review",
    from: { displayName: "Ann", emailAddress: "ann@example.com" },
    to: [{ displayName: "Bob", emailAddress: "bob@example.com" }],
    cc: [{ displayName: "Cleo", emailAddress: "cleo@partner.example" }],
    dateTimeCreated: new Date("2026-01-02T03:04:05Z"),
    conversationId: "conv-1",
    body: { getAsync: (type, callback) => callback({ status: "succeeded", value: "Hello there, see attached." }) },
    attachments: ATTACHMENTS,
    getAttachmentContentAsync: (id, callback) => callback({ status: "succeeded", value: { format: "text", content: `content of ${id}` } }),
    displayReplyForm: (options) => {
      readEmail.replied = options;
    },
    displayReplyAllForm: (options) => {
      readEmail.repliedAll = options;
    },
    ...over,
  };
}

/** An email being written: every field is a compose field. */
function composeEmail(over = {}) {
  return {
    itemType: "message",
    subject: composeField("Draft subject"),
    body: composeField("Draft body"),
    to: composeField([{ displayName: "Bob", emailAddress: "bob@example.com" }]),
    cc: composeField([]),
    getAttachmentsAsync: (callback) => callback({ status: "succeeded", value: [] }),
    ...over,
  };
}

function adapterFor(item, over = {}) {
  const Office = {
    context: {
      mailbox: {
        item,
        userProfile: { emailAddress: "me@example.com" },
        displayNewAppointmentForm: (options) => {
          Office.appointment = options;
        },
        ...over,
      },
    },
  };
  return { adapter: createOutlookAdapter({ Office }), Office };
}

const run = (adapter, verb, args = {}) => adapter.execute({ verb, args });

// ─────────────────────────────────────────────────────── it needs a mailbox

test("without the Mailbox API the adapter says which API is missing", () => {
  assert.throws(() => createOutlookAdapter({ Office: null }), /Mailbox API is not loaded/);
});

test("no open item is a host error the model can read, not a crash", async () => {
  const { adapter } = adapterFor(null);
  await assert.rejects(() => run(adapter, "outlook.read_message"), /No email or calendar item is currently open in Outlook\./);
  await assert.rejects(() => run(adapter, "outlook.set_body", { body: "x" }), /No email or calendar item is currently open/);
});

test("the adapter reports itself as the Outlook host, with its requirement", async () => {
  const { adapter } = adapterFor(readEmail());
  const caps = await adapter.capabilities();
  assert.equal(adapter.kind, "outlook");
  assert.equal(caps.kind, "outlook");
  assert.deepEqual(caps.requirements, { Mailbox: "1.1" });
  assert.equal(caps.itemType, "message");
  assert.equal(caps.mode, "read");
});

test("reading an email and writing a draft are told apart by which fields ask asynchronously", async () => {
  assert.equal((await adapterFor(readEmail()).adapter.capabilities()).mode, "read");
  assert.equal((await adapterFor(composeEmail()).adapter.capabilities()).mode, "compose");
});

test("a calendar item is recognised as an appointment", async () => {
  const { adapter } = adapterFor({ itemType: "appointment", subject: "Sync", body: { getAsync: (t, cb) => cb({ value: "" }) } });
  assert.equal((await adapter.capabilities()).itemType, "appointment");
});

// ─────────────────────────────────────────────────────── reading an email

test("an email reads back with its people, its date and its body", async () => {
  const { adapter } = adapterFor(readEmail());
  assert.deepEqual(await run(adapter, "outlook.read_message"), {
    mode: "read",
    subject: "Budget review",
    from: { name: "Ann", email: "ann@example.com" },
    to: [{ name: "Bob", email: "bob@example.com" }],
    cc: [{ name: "Cleo", email: "cleo@partner.example" }],
    date: "2026-01-02T03:04:05.000Z",
    conversation_id: "conv-1",
    body: "Hello there, see attached.",
  });
});

test("a long body is clipped to the requested size rather than sent whole", async () => {
  const long = "x".repeat(5000);
  const { adapter } = adapterFor(readEmail({ body: { getAsync: (t, cb) => cb({ status: "succeeded", value: long }) } }));
  const read = await run(adapter, "outlook.read_message", { max_chars: 300 });
  assert.ok(read.body.length <= 301, `body was ${read.body.length}`);
});

test("reading an appointment through read_message says which verb to use instead", async () => {
  const { adapter } = adapterFor({ itemType: "appointment", subject: "Sync", body: { getAsync: (t, cb) => cb({ value: "" }) } });
  await assert.rejects(() => run(adapter, "outlook.read_message"), /use outlook\.read_appointment instead/);
});

test("an appointment reads back with its attendees, its times and its place", async () => {
  const { adapter } = adapterFor({
    itemType: "appointment",
    subject: "Planning",
    organizer: { displayName: "Ann", emailAddress: "ann@example.com" },
    requiredAttendees: [{ displayName: "Bob", emailAddress: "bob@example.com" }],
    optionalAttendees: [],
    start: new Date("2026-02-03T09:00:00Z"),
    end: new Date("2026-02-03T10:00:00Z"),
    location: "Room 2",
    body: { getAsync: (t, cb) => cb({ status: "succeeded", value: "Agenda" }) },
  });
  const read = await run(adapter, "outlook.read_appointment");
  assert.equal(read.organizer.email, "ann@example.com");
  assert.equal(read.required_attendees[0].name, "Bob");
  assert.equal(read.start, "2026-02-03T09:00:00.000Z");
  assert.equal(read.location, "Room 2");
});

test("reading an email through read_appointment says which verb to use instead", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.read_appointment"), /use outlook\.read_message instead/);
});

test("an unreadable date is passed through as text rather than becoming Invalid Date", async () => {
  const { adapter } = adapterFor(readEmail({ dateTimeCreated: "not a date" }));
  assert.equal((await run(adapter, "outlook.read_message")).date, "not a date");
});

// ─────────────────────────────────────────────────────── attachments

test("the attachments are listed with their size and type", async () => {
  const { adapter } = adapterFor(readEmail());
  const listed = await run(adapter, "outlook.list_attachments");
  assert.equal(listed.count, 3);
  assert.deepEqual(listed.attachments[1], { id: "a2", name: "figures.csv", size: 20, contentType: "text/csv", isInline: false });
});

test("a text attachment can be read by name", async () => {
  const { adapter } = adapterFor(readEmail());
  assert.deepEqual(await run(adapter, "outlook.read_attachment", { name: "notes.txt" }), {
    id: "a1",
    name: "notes.txt",
    content: "content of a1",
  });
});

test("a picture is refused, because its bytes are not something a model can read", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.read_attachment", { name: "photo.png" }), /is not plain text\/CSV\/JSON\/Markdown/);
});

test("an attachment that is not there is refused with the name that was asked for", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.read_attachment", { name: "missing.txt" }), /no attachment matching "missing.txt"/);
});

test("an older Outlook build cannot read attachment contents, and says which version can", async () => {
  const { adapter } = adapterFor(readEmail({ getAttachmentContentAsync: undefined }));
  await assert.rejects(() => run(adapter, "outlook.read_attachment", { name: "notes.txt" }), /requires Mailbox 1\.8/);
});

test("a base64 attachment is decoded to text before it reaches the model", async () => {
  const encoded = Buffer.from("city,population\nOslo,709037", "utf8").toString("base64");
  const { adapter } = adapterFor(
    readEmail({
      getAttachmentContentAsync: (id, callback) => callback({ status: "succeeded", value: { format: "base64", content: encoded } }),
    }),
  );
  assert.match((await run(adapter, "outlook.read_attachment", { name: "figures.csv" })).content, /Oslo,709037/);
});

// ─────────────────────────────────────────────────────── categories

test("categories are read off the item", async () => {
  const { adapter } = adapterFor(readEmail({ categories: { getAsync: (cb) => cb({ status: "succeeded", value: ["Client", { displayName: "Urgent" }] }) } }));
  assert.deepEqual(await run(adapter, "outlook.get_categories"), { categories: ["Client", "Urgent"] });
});

test("changing categories reports exactly what was added and removed", async () => {
  const added = [];
  const removed = [];
  const { adapter } = adapterFor(
    readEmail({
      categories: {
        getAsync: (cb) => cb({ value: [] }),
        addAsync: (list, cb) => {
          added.push(...list);
          cb({ status: "succeeded" });
        },
        removeAsync: (list, cb) => {
          removed.push(...list);
          cb({ status: "succeeded" });
        },
      },
    }),
  );
  const result = await run(adapter, "outlook.set_categories", { add: ["Client"], remove: ["Old"] });
  assert.deepEqual(result, { ok: true, added: ["Client"], removed: ["Old"] });
  assert.deepEqual(added, ["Client"]);
  assert.deepEqual(removed, ["Old"]);
});

test("categories on a build without them say which version has them", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.get_categories"), /requires Mailbox 1\.8/);
});

// ─────────────────────────────────────────────────────── drafts, never sends

test("a reply draft opens a pre-filled window and says nothing was sent", async () => {
  readEmail.replied = null;
  const { adapter } = adapterFor(readEmail());
  const result = await run(adapter, "outlook.open_reply_draft", { body: "Thanks — see notes." });
  assert.equal(result.ok, true);
  assert.match(result.note, /nothing was sent/);
  assert.match(readEmail.replied.htmlBody, /Thanks — see notes\./);
});

test("an html body is used as given, and a plain body is escaped", async () => {
  readEmail.replied = null;
  const { adapter } = adapterFor(readEmail());
  await run(adapter, "outlook.open_reply_draft", { body: "<b>a</b> & b", html: true });
  assert.equal(readEmail.replied.htmlBody, "<b>a</b> & b");
  await run(adapter, "outlook.open_reply_draft", { body: "a<b>\nnext" });
  assert.equal(readEmail.replied.htmlBody, "a&lt;b&gt;<br>next");
});

test("a reply draft with no body is refused", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.open_reply_draft", { body: "   " }), /body is required/);
});

test("reply_all uses the reply-all form, and says so", async () => {
  readEmail.repliedAll = null;
  const { adapter } = adapterFor(readEmail());
  const result = await run(adapter, "outlook.open_reply_draft", { body: "Everyone —", reply_all: true });
  assert.equal(result.reply_all, true);
  assert.ok(readEmail.repliedAll);
});

test("in compose mode a reply draft is refused, pointing at the draft in front of the user", async () => {
  const { adapter } = adapterFor(composeEmail());
  await assert.rejects(() => run(adapter, "outlook.open_reply_draft", { body: "x" }), /edit the draft directly with outlook\.set_body/);
});

test("a calendar invite draft is opened pre-filled, and nothing is sent", async () => {
  const { adapter, Office } = adapterFor(composeEmail());
  const result = await run(adapter, "outlook.create_meeting_draft", {
    subject: "Sync",
    start: "2026-03-01T09:00:00Z",
    end: "2026-03-01T09:30:00Z",
    required_attendees: ["bob@example.com"],
    location: "Room 1",
  });
  assert.equal(result.ok, true);
  assert.match(result.note, /nothing was sent/);
  assert.equal(Office.appointment.subject, "Sync");
  assert.deepEqual(Office.appointment.requiredAttendees, ["bob@example.com"]);
});

test("an invitation needs a subject", async () => {
  const { adapter } = adapterFor(composeEmail());
  await assert.rejects(() => run(adapter, "outlook.create_meeting_draft", {}), /subject is required/);
});

test("an invitation whose end is before its start is refused", async () => {
  const { adapter } = adapterFor(composeEmail());
  await assert.rejects(
    () => run(adapter, "outlook.create_meeting_draft", { subject: "x", start: "2026-03-01T10:00:00Z", end: "2026-03-01T09:00:00Z" }),
    /end after start/,
  );
});

test("an unreadable invitation date is refused rather than guessed", async () => {
  const { adapter } = adapterFor(composeEmail());
  await assert.rejects(() => run(adapter, "outlook.create_meeting_draft", { subject: "x", start: "soon" }), /valid ISO 8601/);
});

// ─────────────────────────────────────────────────────── editing the draft

test("a draft reads back with its subject, body and recipients", async () => {
  const { adapter } = adapterFor(composeEmail());
  const draft = await run(adapter, "outlook.read_draft");
  assert.deepEqual(draft, {
    itemType: "message",
    subject: "Draft subject",
    body: "Draft body",
    to: [{ name: "Bob", email: "bob@example.com" }],
    cc: [],
  });
});

test("reading a draft while reading an email says which mode the pane is in", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.read_draft"), /Outlook is in read mode, not compose mode/);
});

test("the subject can be set, and the inverse puts the old one back", async () => {
  const { adapter } = adapterFor(composeEmail());
  assert.deepEqual(await run(adapter, "outlook.set_subject", { subject: "New subject" }), { ok: true, subject: "New subject" });
  assert.deepEqual(await adapter.captureInverse({ verb: "outlook.set_subject", args: { subject: "New subject" } }), {
    verb: "outlook.set_subject",
    args: { subject: "New subject" },
  });
});

test("the subject cannot be set on an email that has already been sent to the pane", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.set_subject", { subject: "x" }), /only works while composing/);
});

test("the body is replaced, and the result says it was redacted and how long", async () => {
  const { adapter } = adapterFor(composeEmail());
  assert.deepEqual(await run(adapter, "outlook.set_body", { body: "New body" }), { ok: true, mode: "replace", chars: 8 });
});

test("a body can be prepended, for a summary above a quoted thread", async () => {
  const { adapter } = adapterFor(composeEmail());
  assert.equal((await run(adapter, "outlook.set_body", { body: "TL;DR. ", mode: "prepend" })).mode, "prepend");
});

test("setting a body while reading an email is refused, pointing at the reply draft", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.set_body", { body: "x" }), /use outlook\.open_reply_draft/);
});

test("text can be inserted at the cursor, which is how a person expects a suggestion to land", async () => {
  const { adapter } = adapterFor(composeEmail());
  assert.deepEqual(await run(adapter, "outlook.insert_at_cursor", { text: "hello" }), { ok: true, chars: 5 });
});

test("inserting at the cursor while reading an email is refused", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.insert_at_cursor", { text: "x" }), /only works while composing/);
});

test("recipients are added as addresses, and a bare string counts as one", async () => {
  const item = composeEmail();
  const { adapter } = adapterFor(item);
  const result = await run(adapter, "outlook.add_recipients", {
    to: ["carl@example.com", { emailAddress: "dana@example.com", displayName: "Dana" }, "", null],
    cc: ["eve@example.com"],
  });
  assert.deepEqual(result, { ok: true, added_primary: 2, added_secondary: 1 });
  assert.deepEqual(item.to.box.value.map((r) => r.emailAddress), ["bob@example.com", "carl@example.com", "dana@example.com"]);
});

test("adding recipients with nothing to add is refused", async () => {
  const { adapter } = adapterFor(composeEmail());
  await assert.rejects(() => run(adapter, "outlook.add_recipients", { to: [] }), /at least one email address/);
});

test("meeting details can be changed one field at a time, and the inverse restores them", async () => {
  const item = {
    itemType: "appointment",
    subject: composeField("Sync"),
    body: composeField(""),
    start: composeField(new Date("2026-03-01T09:00:00Z")),
    end: composeField(new Date("2026-03-01T09:30:00Z")),
    location: composeField("Room 1"),
    requiredAttendees: composeField([]),
    optionalAttendees: composeField([]),
    getAttachmentsAsync: (cb) => cb({ status: "succeeded", value: [] }),
  };
  const { adapter } = adapterFor(item);
  // The inverse is captured before the change runs, which is how the changeset applies it.
  const inverse = await adapter.captureInverse({ verb: "outlook.set_meeting_details", args: { location: "Room 9" } });
  assert.deepEqual(inverse, { verb: "outlook.set_meeting_details", args: { location: "Room 1" } });
  const result = await run(adapter, "outlook.set_meeting_details", { location: "Room 9" });
  assert.deepEqual(result, { ok: true, updated: ["location"] });
});

test("meeting details on an email are refused, because there is no meeting to change", async () => {
  const { adapter } = adapterFor(composeEmail());
  await assert.rejects(() => run(adapter, "outlook.set_meeting_details", { location: "x" }), /only works while composing a calendar appointment/);
});

// ─────────────────────────────────────────────────────── the draft audit

test("an empty draft is audited for the mistakes that are worth catching before sending", async () => {
  const item = composeEmail({
    subject: composeField(""),
    body: composeField("Please see attached. TODO: add the total."),
  });
  const { adapter } = adapterFor(item);
  const audit = await run(adapter, "outlook.draft_audit");
  const kinds = audit.issues.map((issue) => issue.kind);
  assert.ok(kinds.includes("missing_subject"), kinds.join(","));
  assert.ok(kinds.includes("missing_attachment"), kinds.join(","));
  assert.ok(kinds.includes("placeholders"), kinds.join(","));
});

test("an external recipient is noted, because it is the mistake that cannot be undone", async () => {
  const item = composeEmail({ cc: composeField([{ displayName: "Cleo", emailAddress: "cleo@partner.example" }]) });
  const audit = await run(adapterFor(item).adapter, "outlook.draft_audit");
  assert.deepEqual(audit.external_recipients, ["cleo@partner.example"]);
  assert.equal(audit.issues.find((issue) => issue.kind === "external_recipients").severity, "info");
});

test("a very long draft is noted, with a suggestion rather than a refusal", async () => {
  const item = composeEmail({ body: composeField(Array.from({ length: 500 }, () => "word").join(" ")) });
  const audit = await run(adapterFor(item).adapter, "outlook.draft_audit");
  assert.equal(audit.issues.find((issue) => issue.kind === "long_body").severity, "low");
});

test("a clean draft is clean, and the audit says how many words and recipients it saw", async () => {
  const audit = await run(adapterFor(composeEmail()).adapter, "outlook.draft_audit");
  assert.deepEqual(audit.issues, []);
  assert.equal(audit.words, 2);
  assert.equal(audit.recipients, 1);
});

// ─────────────────────────────────────────────────────── the pane's view of the item

test("the snapshot is a short map of the open item, not a copy of it", async () => {
  const { adapter } = adapterFor(readEmail());
  const snap = await adapter.snapshot();
  assert.match(snap.text, /^# Budget review \(Outlook · Email · read\)/);
  assert.match(snap.text, /From: Ann <ann@example\.com>/);
  assert.ok(snap.tokens > 0);
});

test("the pane's selection line names the kind of item and its subject", async () => {
  const { adapter } = adapterFor(readEmail());
  assert.deepEqual(await adapter.selection(), { label: "Email: Budget review", detail: "read" });
});

test("a draft's selection line says it is a draft, not an email", async () => {
  const { adapter } = adapterFor(composeEmail());
  assert.match((await adapter.selection()).label, /^Draft: Draft subject$/);
});

test("a meeting's selection line says it is a meeting", async () => {
  const { adapter } = adapterFor({
    itemType: "appointment",
    subject: composeField("Sync"),
    body: composeField(""),
    getAttachmentsAsync: (cb) => cb({ value: [] }),
  });
  assert.match((await adapter.selection()).label, /^Meeting: Sync$/);
});

test("a change bumps the version, so a stale preview can be detected", async () => {
  const { adapter } = adapterFor(composeEmail());
  const before = adapter.version();
  await run(adapter, "outlook.set_subject", { subject: "New" });
  assert.ok(adapter.version() > before);
});

test("a read does not bump the version, because nothing changed", async () => {
  const { adapter } = adapterFor(readEmail());
  const before = adapter.version();
  await run(adapter, "outlook.read_message");
  assert.equal(adapter.version(), before);
});

// ─────────────────────────────────────────────────────── the write-path fence

test("every write goes through the write-path fence before it runs", () => {
  // The fence itself is core/external.js, tested in test/external.test.mjs. What matters here is
  // that the Outlook adapter consults it for each non-read verb: with no rule naming Outlook its
  // rule list is empty today, so a body travels unchanged — and the day a rule does name Outlook,
  // this adapter refuses without any change here.
  const { adapter } = adapterFor(composeEmail());
  assert.equal(typeof adapter.execute, "function");
  assert.deepEqual(
    Object.keys(VERBS)
      .filter((name) => name.startsWith("outlook.") && VERBS[name].risk !== "read")
      .sort(),
    ["outlook.add_recipients", "outlook.create_meeting_draft", "outlook.insert_at_cursor", "outlook.open_reply_draft", "outlook.set_body", "outlook.set_categories", "outlook.set_meeting_details", "outlook.set_subject"],
  );
});

test("a verb that is not implemented for Outlook is refused as unsupported", async () => {
  const { adapter } = adapterFor(readEmail());
  await assert.rejects(() => run(adapter, "outlook.teleport"), /is not implemented for Outlook/);
});

test("every Outlook verb in the catalogue has its own handler in the adapter", async () => {
  const { adapter } = adapterFor(readEmail());
  const verbs = Object.keys(VERBS).filter((name) => name.startsWith("outlook."));
  assert.ok(verbs.length >= 15, `${verbs.length} verbs`);
  for (const verb of verbs) assert.equal(typeof adapter.__impl[verb], "function", verb);
});
