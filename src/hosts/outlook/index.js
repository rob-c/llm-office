// Outlook host adapter (Email & Calendar via Office.context.mailbox).
//
// Deliberately human-in-the-loop and draft-only: there is NO send verb. Every write
// either updates categories, edits an unsent draft, or opens a pre-filled Reply or
// Calendar Invite window for the user to inspect and send manually.

import { HostError, CODES, asHostError } from "../../core/errors.js";
import { VERBS, asBoolean } from "../../core/verbs.js";
import { refuseExternalWrite } from "../../core/external.js";
import { fitToBudget, snapshotText, clip } from "../../core/snapshot.js";
import "./verbs.js";

const TEXT_MIME = /^(text\/|application\/(?:json|xml|csv|javascript|x-yaml))/i;
const TEXT_EXT = /\.(?:txt|md|csv|tsv|json|xml|yaml|yml|vtt|log|html?|ics)$/i;
const MAX_BODY = 12_000;

function asyncResult(invoker) {
  return new Promise((resolve, reject) => {
    try {
      invoker((res) => {
        if (!res || res.status === "succeeded" || res.status === 0 || !res.error) resolve(res?.value);
        else reject(new HostError(CODES.HOST_ERROR, res.error?.message || "Outlook API call failed"));
      });
    } catch (err) {
      reject(asHostError(err));
    }
  });
}

function docIdFrom(item, userEmail) {
  const raw = String(item?.itemId || item?.conversationId || item?.internetMessageId || userEmail || "outlook-draft");
  let h = 2166136261;
  for (let i = 0; i < raw.length; i += 1) {
    h ^= raw.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `doc_${(h >>> 0).toString(36)}`;
}

function normaliseEmailList(list) {
  if (!Array.isArray(list)) return [];
  return list
    .map((entry) => {
      if (typeof entry === "string") return { displayName: entry.trim(), emailAddress: entry.trim() };
      if (entry && typeof entry === "object") {
        const email = String(entry.emailAddress ?? entry.email ?? "").trim();
        return email ? { displayName: String(entry.displayName ?? entry.name ?? email).trim(), emailAddress: email } : null;
      }
      return null;
    })
    .filter((x) => x && x.emailAddress);
}

function formatAddresses(list) {
  if (!Array.isArray(list)) return [];
  return list.map((r) => ({
    name: r?.displayName ?? "",
    email: r?.emailAddress ?? "",
  }));
}

function isComposeField(field) {
  return Boolean(field && typeof field.getAsync === "function");
}

function escapeHtml(text) {
  return String(text ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\r?\n/g, "<br>");
}

export function createOutlookAdapter({ Office = globalThis.Office } = {}) {
  if (!Office?.context?.mailbox) {
    throw new Error("Office.js Mailbox API is not loaded (Office.context.mailbox is missing)");
  }

  let version = 1;
  let queue = Promise.resolve();

  const mailbox = () => Office.context.mailbox;
  const item = () => {
    const it = mailbox()?.item;
    if (!it) throw new HostError(CODES.HOST_ERROR, "No email or calendar item is currently open in Outlook.");
    return it;
  };

  function itemMeta(it) {
    const typeRaw = String(it.itemType ?? "message").toLowerCase();
    const itemType = typeRaw.includes("appoint") ? "appointment" : "message";
    const mode = isComposeField(it.subject) ? "compose" : "read";
    return { itemType, mode };
  }

  async function readSubject(it) {
    if (isComposeField(it.subject)) return String((await asyncResult((cb) => it.subject.getAsync(cb))) ?? "");
    return String(it.subject ?? "");
  }

  async function readBody(it, maxChars = 8000) {
    const raw = await asyncResult((cb) => it.body.getAsync("text", cb));
    return clip(String(raw ?? "").trim(), Math.min(MAX_BODY, Math.max(200, Number(maxChars) || 8000)));
  }

  async function readRecipients(field) {
    if (!field) return [];
    if (isComposeField(field)) {
      const val = await asyncResult((cb) => field.getAsync(cb));
      return formatAddresses(val);
    }
    return formatAddresses(field);
  }

  async function readDateField(field) {
    if (!field) return null;
    const val = isComposeField(field) ? await asyncResult((cb) => field.getAsync(cb)) : field;
    if (!val) return null;
    const d = val instanceof Date ? val : new Date(val);
    return Number.isNaN(d.getTime()) ? String(val) : d.toISOString();
  }

  async function readLocation(it) {
    if (!it.location) return "";
    if (isComposeField(it.location)) return String((await asyncResult((cb) => it.location.getAsync(cb))) ?? "");
    return String(it.location ?? "");
  }

  async function readAttachments(it) {
    if (typeof it.getAttachmentsAsync === "function") {
      const val = await asyncResult((cb) => it.getAttachmentsAsync(cb));
      return Array.isArray(val) ? val : [];
    }
    return Array.isArray(it.attachments) ? it.attachments : [];
  }

  const impl = {
    async "outlook.snapshot"() {
      const it = item();
      const { itemType, mode } = itemMeta(it);
      const subject = await readSubject(it);
      const body = await readBody(it, 600);
      const attachments = await readAttachments(it);
      if (itemType === "appointment") {
        const start = await readDateField(it.start);
        const end = await readDateField(it.end);
        const location = await readLocation(it);
        const required = await readRecipients(it.requiredAttendees);
        return {
          mode,
          itemType,
          subject,
          organizer: it.organizer ? { name: it.organizer.displayName ?? "", email: it.organizer.emailAddress ?? "" } : null,
          start,
          end,
          location,
          attendees: required.length,
          attachments: attachments.length,
          preview: body,
        };
      }
      const to = await readRecipients(it.to);
      const cc = await readRecipients(it.cc);
      return {
        mode,
        itemType,
        subject,
        from: it.from ? { name: it.from.displayName ?? "", email: it.from.emailAddress ?? "" } : null,
        to,
        cc,
        date: await readDateField(it.dateTimeCreated),
        attachments: attachments.length,
        preview: body,
      };
    },

    async "outlook.read_message"(args = {}) {
      const it = item();
      const { mode, itemType } = itemMeta(it);
      if (itemType !== "message") throw new HostError(CODES.INVALID, "The open Outlook item is a calendar appointment — use outlook.read_appointment instead.");
      return {
        mode,
        subject: await readSubject(it),
        from: it.from ? { name: it.from.displayName ?? "", email: it.from.emailAddress ?? "" } : null,
        to: await readRecipients(it.to),
        cc: await readRecipients(it.cc),
        date: await readDateField(it.dateTimeCreated),
        conversation_id: it.conversationId ?? null,
        body: await readBody(it, args.max_chars ?? 8000),
      };
    },

    async "outlook.read_appointment"(args = {}) {
      const it = item();
      const { mode, itemType } = itemMeta(it);
      if (itemType !== "appointment") throw new HostError(CODES.INVALID, "The open Outlook item is an email — use outlook.read_message instead.");
      return {
        mode,
        subject: await readSubject(it),
        organizer: it.organizer ? { name: it.organizer.displayName ?? "", email: it.organizer.emailAddress ?? "" } : null,
        required_attendees: await readRecipients(it.requiredAttendees),
        optional_attendees: await readRecipients(it.optionalAttendees),
        start: await readDateField(it.start),
        end: await readDateField(it.end),
        location: await readLocation(it),
        body: await readBody(it, args.max_chars ?? 8000),
      };
    },

    async "outlook.list_attachments"() {
      const it = item();
      const list = await readAttachments(it);
      return {
        count: list.length,
        attachments: list.map((a) => ({
          id: a.id,
          name: a.name ?? "",
          size: a.size ?? 0,
          contentType: a.contentType ?? "",
          isInline: Boolean(a.isInline),
        })),
      };
    },

    async "outlook.read_attachment"(args = {}) {
      const it = item();
      if (typeof it.getAttachmentContentAsync !== "function") {
        throw new HostError(CODES.UNSUPPORTED, "reading attachment contents requires Mailbox 1.8");
      }
      const list = await readAttachments(it);
      const hit = list.find((a) => (args.id && a.id === args.id) || (args.name && a.name === args.name));
      if (!hit) throw new HostError(CODES.INVALID, `no attachment matching ${JSON.stringify(args.name || args.id)}`);
      if (!TEXT_MIME.test(hit.contentType ?? "") && !TEXT_EXT.test(hit.name ?? "")) {
        throw new HostError(CODES.INVALID, `attachment “${hit.name}” (${hit.contentType || "binary"}) is not plain text/CSV/JSON/Markdown`);
      }
      const res = await asyncResult((cb) => it.getAttachmentContentAsync(hit.id, cb));
      let text = String(res?.content ?? "");
      if (res?.format === "base64" && text) {
        try {
          const bin = atob(text);
          const bytes = Uint8Array.from(bin, (c) => c.charCodeAt(0));
          text = new TextDecoder().decode(bytes);
        } catch { /* keep raw if decode fails */ }
      }
      return { id: hit.id, name: hit.name, content: clip(text, MAX_BODY) };
    },

    async "outlook.get_categories"() {
      const it = item();
      if (!it.categories || typeof it.categories.getAsync !== "function") {
        throw new HostError(CODES.UNSUPPORTED, "reading categories requires Mailbox 1.8");
      }
      const cats = await asyncResult((cb) => it.categories.getAsync(cb));
      return { categories: (cats ?? []).map((c) => (typeof c === "string" ? c : c.displayName)) };
    },

    async "outlook.set_categories"(args = {}) {
      const it = item();
      if (!it.categories || typeof it.categories.addAsync !== "function") {
        throw new HostError(CODES.UNSUPPORTED, "updating categories requires Mailbox 1.8");
      }
      const toAdd = Array.isArray(args.add) ? args.add.map(String).filter(Boolean) : [];
      const toRemove = Array.isArray(args.remove) ? args.remove.map(String).filter(Boolean) : [];
      if (toAdd.length) await asyncResult((cb) => it.categories.addAsync(toAdd, cb));
      if (toRemove.length) await asyncResult((cb) => it.categories.removeAsync(toRemove, cb));
      return { ok: true, added: toAdd, removed: toRemove };
    },

    async "outlook.open_reply_draft"(args = {}) {
      const it = item();
      const body = String(args.body ?? "");
      if (!body.trim()) throw new HostError(CODES.INVALID, "body is required for open_reply_draft");
      const html = asBoolean(args.html, "html") ?? false;
      const replyAll = asBoolean(args.reply_all, "reply_all") ?? false;
      const htmlBody = html ? body : escapeHtml(body);
      const fn = replyAll ? it.displayReplyAllForm : it.displayReplyForm;
      if (typeof fn !== "function") {
        throw new HostError(CODES.UNSUPPORTED, "open_reply_draft is only available when reading an email (in compose mode, edit the draft directly with outlook.set_body)");
      }
      fn.call(it, { htmlBody });
      return { ok: true, reply_all: replyAll, note: "Reply draft opened for review — nothing was sent." };
    },

    async "outlook.create_meeting_draft"(args = {}) {
      const mb = mailbox();
      if (typeof mb.displayNewAppointmentForm !== "function") {
        throw new HostError(CODES.UNSUPPORTED, "creating a calendar draft is not available on this Outlook build");
      }
      const subject = String(args.subject ?? "").trim();
      if (!subject) throw new HostError(CODES.INVALID, "subject is required for create_meeting_draft");
      const start = args.start ? new Date(args.start) : new Date(Date.now() + 3600_000);
      const end = args.end ? new Date(args.end) : new Date(start.getTime() + 1800_000);
      if (Number.isNaN(start.getTime()) || Number.isNaN(end.getTime()) || end <= start) {
        throw new HostError(CODES.INVALID, "start and end must be valid ISO 8601 timestamps with end after start");
      }
      mb.displayNewAppointmentForm({
        requiredAttendees: Array.isArray(args.required_attendees) ? args.required_attendees.map(String) : [],
        optionalAttendees: Array.isArray(args.optional_attendees) ? args.optional_attendees.map(String) : [],
        start,
        end,
        location: String(args.location ?? ""),
        subject,
        body: String(args.body ?? ""),
      });
      return { ok: true, subject, start: start.toISOString(), end: end.toISOString(), note: "Calendar invite draft opened for review — nothing was sent." };
    },

    async "outlook.read_draft"(args = {}) {
      const it = item();
      const { mode, itemType } = itemMeta(it);
      if (mode !== "compose") throw new HostError(CODES.INVALID, "Outlook is in read mode, not compose mode — use outlook.read_message or outlook.read_appointment.");
      const base = {
        itemType,
        subject: await readSubject(it),
        body: await readBody(it, args.max_chars ?? 8000),
      };
      if (itemType === "appointment") {
        return {
          ...base,
          required_attendees: await readRecipients(it.requiredAttendees),
          optional_attendees: await readRecipients(it.optionalAttendees),
          start: await readDateField(it.start),
          end: await readDateField(it.end),
          location: await readLocation(it),
        };
      }
      return {
        ...base,
        to: await readRecipients(it.to),
        cc: await readRecipients(it.cc),
      };
    },

    async "outlook.set_subject"(args = {}) {
      const it = item();
      if (!isComposeField(it.subject) || typeof it.subject.setAsync !== "function") {
        throw new HostError(CODES.INVALID, "set_subject only works while composing an email or calendar invite draft");
      }
      const subject = String(args.subject ?? "");
      await asyncResult((cb) => it.subject.setAsync(subject, cb));
      return { ok: true, subject };
    },

    async "outlook.set_body"(args = {}) {
      const it = item();
      if (itemMeta(it).mode !== "compose") {
        throw new HostError(CODES.INVALID, "set_body only works in compose mode — use outlook.open_reply_draft when reading an email");
      }
      const body = String(args.body ?? "");
      const coercionType = args.html ? "html" : "text";
      if (args.mode === "prepend" && typeof it.body.prependAsync === "function") {
        await asyncResult((cb) => it.body.prependAsync(body, { coercionType }, cb));
      } else if (typeof it.body.setAsync === "function") {
        await asyncResult((cb) => it.body.setAsync(body, { coercionType }, cb));
      } else {
        throw new HostError(CODES.UNSUPPORTED, "body.setAsync is unavailable on this Outlook item");
      }
      return { ok: true, mode: args.mode === "prepend" ? "prepend" : "replace", chars: body.length };
    },

    async "outlook.insert_at_cursor"(args = {}) {
      const it = item();
      if (itemMeta(it).mode !== "compose" || typeof it.body.setSelectedDataAsync !== "function") {
        throw new HostError(CODES.INVALID, "insert_at_cursor only works while composing a draft");
      }
      const text = String(args.text ?? "");
      await asyncResult((cb) => it.body.setSelectedDataAsync(text, { coercionType: args.html ? "html" : "text" }, cb));
      return { ok: true, chars: text.length };
    },

    async "outlook.add_recipients"(args = {}) {
      const it = item();
      const { mode, itemType } = itemMeta(it);
      if (mode !== "compose") throw new HostError(CODES.INVALID, "add_recipients only works in compose mode");
      const primary = normaliseEmailList(args.to);
      const secondary = normaliseEmailList(args.cc);
      if (!primary.length && !secondary.length) throw new HostError(CODES.INVALID, "provide at least one email address in to or cc");
      const primaryField = itemType === "appointment" ? it.requiredAttendees : it.to;
      const secondaryField = itemType === "appointment" ? it.optionalAttendees : it.cc;
      if (primary.length && typeof primaryField?.addAsync === "function") {
        await asyncResult((cb) => primaryField.addAsync(primary, cb));
      }
      if (secondary.length && typeof secondaryField?.addAsync === "function") {
        await asyncResult((cb) => secondaryField.addAsync(secondary, cb));
      }
      return { ok: true, added_primary: primary.length, added_secondary: secondary.length };
    },

    async "outlook.set_meeting_details"(args = {}) {
      const it = item();
      const { mode, itemType } = itemMeta(it);
      if (mode !== "compose" || itemType !== "appointment") {
        throw new HostError(CODES.INVALID, "set_meeting_details only works while composing a calendar appointment");
      }
      const updated = [];
      if (args.start) {
        const d = new Date(args.start);
        if (Number.isNaN(d.getTime())) throw new HostError(CODES.INVALID, `invalid start date: ${args.start}`);
        await asyncResult((cb) => it.start.setAsync(d, cb));
        updated.push("start");
      }
      if (args.end) {
        const d = new Date(args.end);
        if (Number.isNaN(d.getTime())) throw new HostError(CODES.INVALID, `invalid end date: ${args.end}`);
        await asyncResult((cb) => it.end.setAsync(d, cb));
        updated.push("end");
      }
      if (args.location !== undefined) {
        await asyncResult((cb) => it.location.setAsync(String(args.location), cb));
        updated.push("location");
      }
      return { ok: true, updated };
    },

    async "outlook.draft_audit"() {
      const it = item();
      const { mode, itemType } = itemMeta(it);
      const subject = await readSubject(it);
      const body = await readBody(it, 10_000);
      const attachments = await readAttachments(it);
      const recipients = [
        ...(await readRecipients(itemType === "appointment" ? it.requiredAttendees : it.to)),
        ...(await readRecipients(itemType === "appointment" ? it.optionalAttendees : it.cc)),
      ];
      const userEmail = String(mailbox()?.userProfile?.emailAddress ?? "").toLowerCase();
      const ownDomain = userEmail.includes("@") ? userEmail.split("@")[1] : "";

      const issues = [];
      if (!subject.trim()) issues.push({ severity: "high", kind: "missing_subject", message: "Subject line is blank." });
      else if (subject.length > 100) issues.push({ severity: "low", kind: "long_subject", message: `Subject is ${subject.length} characters (consider trimming under 80).` });

      if (/\b(attach(?:ed|ing|ment)|enclosed|see attached)\b/i.test(body) && attachments.length === 0) {
        issues.push({ severity: "high", kind: "missing_attachment", message: "Body mentions an attachment, but 0 files are attached." });
      }
      const placeholderMatches = body.match(/\b(TODO|TBD|TBA|FIXME|XXX)\b|\[(?:INSERT|NAME|DATE|TBD|TODO)[^\]]*\]/gi) ?? [];
      if (placeholderMatches.length) {
        issues.push({ severity: "high", kind: "placeholders", message: `Unresolved placeholders found: ${[...new Set(placeholderMatches)].slice(0, 5).join(", ")}` });
      }
      const externalRecipients = ownDomain
        ? recipients.filter((r) => r.email && r.email.includes("@") && r.email.toLowerCase().split("@")[1] !== ownDomain).map((r) => r.email)
        : [];
      if (externalRecipients.length) {
        issues.push({ severity: "info", kind: "external_recipients", message: `${externalRecipients.length} external recipient(s): ${externalRecipients.slice(0, 5).join(", ")}` });
      }
      const words = body.split(/\s+/).filter(Boolean).length;
      if (words > 400) {
        issues.push({ severity: "low", kind: "long_body", message: `Draft is ${words} words — consider a TL;DR or bullet summary at the top.` });
      }

      return {
        mode,
        itemType,
        words,
        attachments: attachments.length,
        recipients: recipients.length,
        external_recipients: externalRecipients,
        issues,
      };
    },
  };

  async function execute({ verb, args = {} }) {
    const fn = impl[verb];
    if (!fn) throw new HostError(CODES.UNSUPPORTED, `${verb} is not implemented for Outlook in this build`);
    if (VERBS[verb]?.risk !== "read") refuseExternalWrite({ host: "outlook", verb, args });
    const result = await fn(args);
    if (VERBS[verb] && VERBS[verb].risk !== "read") version += 1;
    return result;
  }

  async function captureInverse(change) {
    const { verb, args = {} } = change;
    try {
      const it = item();
      if (verb === "outlook.set_subject") {
        return { verb: "outlook.set_subject", args: { subject: await readSubject(it) } };
      }
      if (verb === "outlook.set_body") {
        const html = asBoolean(args.html, "html") ?? false;
        const before = await asyncResult((cb) => it.body.getAsync(html ? "html" : "text", cb));
        return { verb: "outlook.set_body", args: { body: String(before ?? ""), mode: "replace", html } };
      }
      if (verb === "outlook.set_categories") {
        return { verb: "outlook.set_categories", args: { add: args.remove ?? [], remove: args.add ?? [] } };
      }
      if (verb === "outlook.set_meeting_details") {
        const back = {};
        if (args.start) back.start = await readDateField(it.start);
        if (args.end) back.end = await readDateField(it.end);
        if (args.location !== undefined) back.location = await readLocation(it);
        return Object.keys(back).length ? { verb: "outlook.set_meeting_details", args: back } : null;
      }
    } catch {
      return null;
    }
    return null;
  }

  async function capabilities() {
    let it = null;
    try {
      it = item();
    } catch {
      it = null;
    }
    const meta = it ? itemMeta(it) : { itemType: "message", mode: "read" };
    return {
      kind: "outlook",
      requirements: { Mailbox: "1.1" },
      unavailable: {},
      documentId: docIdFrom(it, mailbox()?.userProfile?.emailAddress),
      url: null,
      readOnly: false,
      mode: meta.mode,
      itemType: meta.itemType,
      size: { unit: "items", value: 1 },
    };
  }

  async function snapshot({ budgetTokens = 900 } = {}) {
    const data = await impl["outlook.snapshot"]().catch(() => ({ mode: "read", itemType: "message", subject: "(no open item)" }));
    return fitToBudget(data, { budgetTokens, render: (d) => snapshotText("outlook", d) });
  }

  async function selection() {
    try {
      const it = item();
      const { mode, itemType } = itemMeta(it);
      const subject = await readSubject(it);
      return {
        label: `${itemType === "appointment" ? "Meeting" : mode === "compose" ? "Draft" : "Email"}: ${clip(subject || "(no subject)", 36)}`,
        detail: mode,
      };
    } catch {
      return null;
    }
  }

  async function facts() {
    const it = item();
    return { ...itemMeta(it), subject: await readSubject(it) };
  }

  async function mentionables() {
    const it = item();
    const atts = await readAttachments(it);
    return { attachments: atts.map((a) => ({ id: a.id, name: a.name })) };
  }

  return {
    kind: "outlook",
    capabilities,
    facts,
    snapshot,
    selection,
    mentionables,
    execute,
    captureInverse,
    navigate: async () => {},
    version: () => version,
    withLock(fn) {
      const next = queue.then(fn, fn);
      queue = next.catch(() => {});
      return next;
    },
    __impl: impl,
  };
}
