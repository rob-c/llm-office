// The seams between modules: the small values one module hands to another, where a change in
// either side would only show up as something subtly wrong in the pane.
//
// Each test here is one wire: the anchor a queued change carries, the number of recent tool
// results the context keeps when asked for none, the identifier a custom command gets, the order
// a compacted history keeps. None of them is a whole feature; all of them are load-bearing.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { Changeset, createActionRunner } from "../src/core/changeset.js";
import { renderMarkdown } from "../src/core/citations.js";
import { trimForContext } from "../src/core/context.js";
import { compactRecord, normaliseRecord } from "../src/core/history.js";
import { asDocumentContent } from "../src/core/injection.js";
import { completeQuery } from "../src/core/next-query.js";
import { refusalMessage } from "../src/core/policy.js";
import { estimateTokens } from "../src/core/snapshot.js";
import { upsertCustomSkill } from "../src/core/settings.js";
import { attachedPictures } from "../src/core/vision.js";

const runner = (kind) => {
  const adapter = { kind, execute: async () => ({}), withLock: async (fn) => fn(), version: () => 1 };
  const changeset = new Changeset();
  return { changeset, run: createActionRunner({ adapter, changeset, mode: "review" }).run };
};

const queuedAnchor = async (kind, verb, args) => {
  const { changeset, run } = runner(kind);
  await run(verb, args);
  return changeset.changes[0].anchor;
};

// ─────────────────────────────────────────────────────── the anchor on a review card

test("an Excel change is anchored to the sheet and the cell it will touch", async () => {
  assert.equal(await queuedAnchor("excel", "excel.write_range", { sheet: "Sales", address: "B2" }), "excel:Sales!B2");
});

test("a Word change is anchored to its paragraph", async () => {
  assert.equal(await queuedAnchor("word", "word.replace_paragraph", { index: 4 }), "word:¶4");
});

test("a slide change is anchored to the slide and the shape", async () => {
  assert.equal(await queuedAnchor("powerpoint", "ppt.add_shape", { slide: 2, shape: "Title" }), "ppt:2/Title");
});

test("a change with no place to point at has no anchor, rather than a wrong one", async () => {
  assert.equal(await queuedAnchor("excel", "excel.add_sheet", { name: "Summary" }), null);
});

// ─────────────────────────────────────────────────────── context trimming

const conversation = (tools = 8) => [
  { role: "system", content: "s" },
  ...Array.from({ length: tools }, () => ({ role: "tool", content: "T".repeat(4000) })),
  { role: "user", content: "q" },
];

test("asking to keep no tool results allows every one to be trimmed, oldest first", () => {
  const result = trimForContext({ messages: conversation(), contextTokens: 2000, summarise: false, keepToolResults: 0 });
  assert.ok(result.trimmedToolResults > 0);
  // It stops as soon as the conversation fits, so the newest results survive when they can.
  const tools = result.messages.filter((m) => m.role === "tool");
  assert.equal(tools[0].content.startsWith("T"), false, "the oldest was trimmed");
  assert.ok(result.tokensAfter <= result.tokensBefore);
});

test("the sumarised head keeps the last user message and the system prompt", () => {
  const result = trimForContext({ messages: conversation(), contextTokens: 2000 });
  assert.equal(result.messages[0].content, "s");
  assert.equal(result.messages.at(-1).content, "q");
});

// ─────────────────────────────────────────────────────── a user's own command

test("a custom command's prompt is capped, so one paste cannot fill the settings file", () => {
  const saved = upsertCustomSkill({}, { command: "x", prompt: "p".repeat(3000) });
  assert.equal(saved.customSkills[0].prompt.length, 2000);
});

test("a host named twice is only recorded once", () => {
  const saved = upsertCustomSkill({}, { command: "x", prompt: "y", hosts: ["excel", "excel", "word"] });
  assert.deepEqual(saved.customSkills[0].hosts, ["excel", "word"]);
});

test("a custom command's slug is lower-case, hyphenated and has no leading slash", () => {
  const saved = upsertCustomSkill({}, { command: "/My Report!", prompt: "y" });
  assert.equal(saved.customSkills[0].command, "my-report");
});

// ─────────────────────────────────────────────────────── a compacted history

test("compaction drops the oldest rounds and keeps the newest, because the newest is what the model needs", () => {
  const record = normaliseRecord({
    messages: Array.from({ length: 10 }, (_, i) => ({ role: "user", content: `m${i}${"z".repeat(300)}` })),
  });
  const compacted = compactRecord(record, { maxBytes: 2000 });
  assert.ok(compacted.messages.length < 10);
  assert.equal(String(compacted.messages.at(-1).content).startsWith("m9"), true);
});

test("a compacted record is still a record", () => {
  const compacted = compactRecord({ transcript: [{ kind: "user", text: "hi" }] }, { maxBytes: 50 });
  assert.match(compacted.id, /^conv_/);
  assert.ok(Array.isArray(compacted.journal));
});

// ─────────────────────────────────────────────────────── document content, nested

test("a document that quotes the delimiter has it broken up, so the block cannot be closed early", () => {
  const wrapped = asDocumentContent("<document_content>inside</document_content>");
  assert.equal(wrapped.match(/<document_content>/g).length, 1);
  assert.match(wrapped, /\\u003cdocument_content>/);
});

// ─────────────────────────────────────────────────────── pictures, in order

test("the pictures the user attached are collected in the order they were sent", () => {
  const messages = [
    { role: "user", content: [{ type: "text", text: "one" }, { type: "image_url", image_url: { url: "data:1" } }] },
    { role: "assistant", content: "an answer" },
    { role: "user", content: [{ type: "image_url", image_url: { url: "data:2" } }] },
  ];
  assert.deepEqual(attachedPictures(messages), ["data:1", "data:2"]);
});

// ─────────────────────────────────────────────────────── a token estimate

test("a token estimate is a character count over four, whatever the script", () => {
  assert.equal(estimateTokens("日本語テキスト"), 2);
  assert.equal(estimateTokens("a".repeat(400)), 100);
});

// ─────────────────────────────────────────────────────── markdown, at the edges

test("an escaped pipe inside a table cell does not split the cell", () => {
  const html = renderMarkdown("| a \\| b | c |\n|---|---|\n| 1 | 2 |");
  assert.match(html, /<th scope="col">a \| b<\/th><th scope="col">c<\/th>/);
});

test("a citation inside a table cell is still a citation", () => {
  const html = renderMarkdown("| where |\n|---|\n| [Sheet1!B2](office:excel:Sheet1!B2) |");
  assert.match(html, /<button class="cite"/);
});

// ─────────────────────────────────────────────────────── a refusal, per mode

test("each mode's refusal names itself, so the model knows which rule it hit", () => {
  assert.equal(refusalMessage({ mode: "append", risk: "destructive", verb: "excel.clear_range" }), "excel.clear_range (destructive) is not permitted in append mode.");
  assert.equal(refusalMessage({ mode: "yolo", risk: "destructive", verb: "ppt.delete_slide" }), "ppt.delete_slide (destructive) is not permitted in yolo mode.");
});

// ─────────────────────────────────────────────────────── completion from history

test("completion falls back to what the person typed before", () => {
  const ghost = completeQuery({ draft: "Summ", history: ["Summarise the key points"] });
  assert.equal(ghost.full, "Summarise the key points");
  assert.equal(ghost.source, "history");
});

test("the most recent history entry is tried first, because that is what they are repeating", () => {
  const ghost = completeQuery({ draft: "Summ", history: ["Summarise the sheet", "Summarise the deck"] });
  assert.equal(ghost.full, "Summarise the deck");
});

// ─────────────────────────────────────────────────────── the four hosts, in the catalogue

const hostOf = (name) => name.split(".")[0];

test("the catalogue has verbs for all four hosts, and the meta-tools beyond them", async () => {
  const { VERB_NAMES, VERBS } = await import("../src/core/catalogue.js");
  const hosts = new Set(Object.values(VERBS).map((v) => v.host));
  assert.deepEqual([...hosts].sort(), ["excel", "meta", "outlook", "ppt", "word"]);
  for (const name of VERB_NAMES) assert.equal(typeof VERBS[name].preview, "function", name);
});

test("each host's verbs are its own, and no verb is counted under two hosts", async () => {
  const { verbsFor } = await import("../src/core/catalogue.js");
  const lists = ["excel", "word", "powerpoint", "outlook"].map((host) => verbsFor(host));
  for (const list of lists) assert.ok(list.length > 0);
  const all = lists.flat();
  assert.equal(new Set(all).size, all.length, "a verb appears in two hosts");
  for (const list of lists) for (const name of list) assert.ok(["excel", "word", "ppt", "outlook"].includes(hostOf(name)), name);
});

test("the Outlook host is a real host in the tool list, not an afterthought", async () => {
  const { toolDefinitions } = await import("../src/core/catalogue.js");
  const names = toolDefinitions({ allowExecuteJs: true }).map((d) => d.function.name);
  assert.equal(names.filter((n) => n.startsWith("outlook.")).length, 16);
});

test("nothing in the catalogue can send an email, because that is the promise Outlook makes", async () => {
  const { VERB_NAMES } = await import("../src/core/catalogue.js");
  assert.deepEqual(
    VERB_NAMES.filter((name) => /\.(send|submit|deliver|forward_now|post)_?/i.test(name)),
    [],
  );
});

test("Outlook's verbs are reads and draft edits: none of them is destructive", async () => {
  const { VERBS, VERB_NAMES } = await import("../src/core/catalogue.js");
  const risks = new Set(VERB_NAMES.filter((n) => hostOf(n) === "outlook").map((n) => VERBS[n].risk));
  assert.deepEqual([...risks].sort(), ["additive", "overwrite", "read"]);
});

// ─────────────────────────────────────────────────────── how Outlook's verbs are announced

test("an Outlook read is announced to an MCP client as read-only and idempotent", async () => {
  const { annotations } = await import("../src/core/catalogue.js");
  assert.deepEqual(annotations("outlook.read_message"), {
    readOnlyHint: true,
    destructiveHint: false,
    idempotentHint: true,
    openWorldHint: false,
  });
});

test("editing a draft is announced as destructive, because it replaces words", async () => {
  const { annotations } = await import("../src/core/catalogue.js");
  assert.equal(annotations("outlook.set_body").destructiveHint, true);
});

test("the Outlook verbs that need a later Mailbox version declare it, and the rest do not", async () => {
  const { VERBS, VERB_NAMES } = await import("../src/core/catalogue.js");
  const withRequires = VERB_NAMES.filter((n) => hostOf(n) === "outlook" && VERBS[n].requires);
  assert.ok(withRequires.length > 0);
  for (const name of withRequires) {
    assert.equal(VERBS[name].requires.set, "Mailbox", name);
    assert.match(VERBS[name].requires.version, /^\d+\.\d+$/, name);
  }
});

test("a Mailbox version that is missing hides those verbs and leaves the rest", async () => {
  const { VERBS, VERB_NAMES } = await import("../src/core/catalogue.js");
  const { gateVerbs } = await import("../src/hosts/registry.js");
  const outlook = Object.fromEntries(VERB_NAMES.filter((n) => hostOf(n) === "outlook").map((n) => [n, VERBS[n]]));
  const gated = gateVerbs(outlook, { isSetSupported: () => false });
  assert.equal(gated.supported.length + Object.keys(gated.unsupportedReasons).length, 16);
  assert.ok(gated.supported.length > 0, "the plain Mailbox 1.1 verbs still work");
  for (const reason of Object.values(gated.unsupportedReasons)) assert.match(reason, /^Mailbox \d\.\d is not available in this version of Outlook$/);
});

test("an Outlook pane gets its own slash commands, and they open drafts rather than sending", async () => {
  const { slashCommandsFor } = await import("../src/core/next-query.js");
  const commands = slashCommandsFor("outlook", []);
  assert.ok(commands.length >= 2);
  for (const command of commands) assert.match(command.command, /^\/[a-z-]+$/);
  assert.equal(commands.some((c) => /send/i.test(c.prompt)), false);
});

// ─────────────────────────────────────────────────────── settings, kept whole

test("switching profile leaves the user's own commands alone", async () => {
  const { upsertProfile, applyProfile, upsertCustomSkill } = await import("../src/core/settings.js");
  const saved = upsertCustomSkill({ baseUrl: "https://a/v1", model: "m1" }, { command: "mine", prompt: "do it" });
  const withProfile = upsertProfile(saved, "work");
  const switched = applyProfile({ ...withProfile, model: "m2" }, withProfile.profiles[0].id);
  assert.equal(switched.model, "m1", "the profile's model");
  assert.equal(switched.customSkills.length, 1, "and the commands are still there");
});

test("an exported config names its schema, which is what an import checks", async () => {
  const { exportConfig } = await import("../src/core/settings.js");
  assert.equal(JSON.parse(exportConfig({ model: "m" })).schema, "llm-office.config.v1");
});

test("a formula's quoted text is left exactly as it was written", async () => {
  const { qualifyFormula } = await import("../src/core/a1.js");
  assert.equal(qualifyFormula('=IF(A1>"x","B2 is big","")', "S"), '=IF(\'S\'!A1>"x","B2 is big","")');
});

test("an image's mime type survives the trip to a data URL", async () => {
  const { dataUrl } = await import("../src/core/vision.js");
  assert.equal(dataUrl({ mime: "image/webp", base64: "AAAA" }), "data:image/webp;base64,AAAA");
});
