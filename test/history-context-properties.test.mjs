// Context trimming and stored history, under generated input.
//
// These two are where a long session either keeps working or breaks in a way nobody can see: the
// context trimmer can cut a conversation in half mid tool round (and the gateway then refuses the
// next turn), and the history compactor can quietly lose the newest exchange instead of the oldest.
// Both take whatever the model and the user produced, so the cases below are generated.

import assert from "node:assert/strict";
import test from "node:test";
import { TOOL_MARKER, trimForContext } from "../src/core/context.js";
import {
  compactRecord,
  decryptEnvelope,
  encryptEnvelope,
  formatChangelogMarkdown,
  normaliseRecord,
} from "../src/core/history.js";

/** mulberry32: the same sequence every run. */
function seeded(seed) {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
const random = seeded(0x7a11ce);
const pick = (list) => list[Math.floor(random() * list.length)];
const between = (lo, hi) => lo + Math.floor(random() * (hi - lo + 1));
const repeat = (n, make) => Array.from({ length: n }, (_, i) => make(i));

// ─────────────────────────────────────────────────────── a conversation that has to be trimmed

/** A turn with `rounds` tool calls, each answered, then a question. */
function conversation(rounds, size) {
  return [
    { role: "system", content: "system prompt ".repeat(8) },
    ...repeat(rounds, (i) => ({ role: "assistant", content: `round ${i}`, tool_calls: [{ id: `call-${i}`, type: "function", function: { name: "excel.read_range", arguments: "{}" } }] })),
    ...repeat(rounds, (i) => ({ role: "tool", tool_call_id: `call-${i}`, content: "T".repeat(size) })),
    { role: "user", content: "and now?" },
  ];
}

const CONVERSATIONS = repeat(15, () => conversation(between(4, 12), between(500, 4000)));

for (const [index, messages] of CONVERSATIONS.entries()) {
  test(`trim #${index + 1} never makes the conversation bigger`, () => {
    for (const contextTokens of [2000, 4000, 8000]) {
      const result = trimForContext({ messages, contextTokens });
      assert.ok(result.tokensAfter <= result.tokensBefore, `${result.tokensBefore} → ${result.tokensAfter}`);
      assert.deepEqual(result.messages.length > 0, true);
    }
  });
}

for (const [index, messages] of CONVERSATIONS.entries()) {
  test(`trim #${index + 1} in a turn in progress keeps every tool call paired with its result`, () => {
    // `summarise: false` is what `runAgent` asks for: it may shorten a result but must never drop a
    // message, because the wire format refuses an unanswered call on the next turn.
    const result = trimForContext({ messages, contextTokens: 2000, summarise: false });
    const answered = new Set(result.messages.filter((m) => m.role === "tool").map((m) => m.tool_call_id));
    const asked = result.messages.filter((m) => m.role === "assistant").flatMap((m) => (m.tool_calls ?? []).map((c) => c.id));
    for (const id of asked) assert.ok(answered.has(id), `${id} was left unanswered`);
  });
}

for (const [index, messages] of CONVERSATIONS.entries()) {
  test(`trim #${index + 1} keeps the system prompt first and the question last`, () => {
    const result = trimForContext({ messages, contextTokens: 2000 });
    assert.equal(result.messages[0].role, "system", "the prompt stays at the top");
    assert.equal(result.messages.at(-1).content, "and now?", "the question being asked survives");
  });
}

for (const [index, messages] of CONVERSATIONS.entries()) {
  test(`trim #${index + 1} counts the results it trimmed, and marks exactly those`, () => {
    const result = trimForContext({ messages, contextTokens: 2000, summarise: false });
    const marked = result.messages.filter((m) => m.content === TOOL_MARKER).length;
    assert.equal(marked, result.trimmedToolResults, `${marked} markers for a count of ${result.trimmedToolResults}`);
    if (result.trimmedToolResults > 0) assert.equal(result.trimmed, true);
  });
}

for (const [index, messages] of CONVERSATIONS.slice(0, 10).entries()) {
  test(`trim #${index + 1} is a fixed point: trimming twice changes nothing the second time`, () => {
    const once = trimForContext({ messages, contextTokens: 4000, summarise: false });
    const twice = trimForContext({ messages: once.messages, contextTokens: 4000, summarise: false });
    assert.equal(twice.trimmed, false);
    assert.deepEqual(twice.messages, once.messages);
  });
}

for (const [index, messages] of CONVERSATIONS.slice(0, 10).entries()) {
  test(`trim #${index + 1} leaves a conversation that already fits untouched`, () => {
    const result = trimForContext({ messages, contextTokens: 2_000_000 });
    assert.equal(result.messages, messages, "the same array, not a copy");
    assert.equal(result.trimmed, false);
    assert.equal(result.note, "");
  });
}

// ─────────────────────────────────────────────────────── a record, as the store keeps it

function transcriptEntry(kind) {
  return {
    kind,
    text: pick(["hello", "a longer answer ".repeat(between(1, 20)), ""]),
    ...(kind === "user" ? { rawPrompt: pick(["what is this?", "fix the total"]) } : {}),
    ...(kind === "assistant" ? { thinking: "t".repeat(between(0, 1200)), durationMs: between(10, 900) } : {}),
  };
}

const RECORDS = repeat(15, () =>
  normaliseRecord({
    title: pick(["", "A conversation", "x".repeat(200)]),
    host: pick(["excel", "word", "powerpoint", "outlook"]),
    transcript: repeat(between(1, 6), (i) => transcriptEntry(i === 0 ? "user" : pick(["user", "assistant"]))),
    messages: repeat(between(0, 8), (i) => ({ role: pick(["user", "assistant", "tool"]), content: "m".repeat(between(0, 900)), ...(i % 3 === 0 ? { image_url: { url: "data:image/png;base64,AAAA" } } : {}) })),
    journal: repeat(between(0, 4), (i) => ({ id: `c${i}`, verb: "excel.write_range", preview: "write", risk: "overwrite", at: "2026-01-01T00:00:00.000Z" })),
  }),
);

for (const [index, record] of RECORDS.entries()) {
  test(`record #${index + 1} normalises to itself`, () => {
    assert.deepEqual(normaliseRecord(record), record);
  });
}

for (const [index, record] of RECORDS.entries()) {
  test(`record #${index + 1} always has what the store and the sidebar read`, () => {
    assert.match(record.id, /^conv_/);
    assert.ok(record.title.length > 0);
    assert.ok(record.title.length <= 120);
    for (const key of ["host", "docId", "createdAt", "updatedAt", "mode"]) assert.equal(typeof record[key], "string", key);
    for (const key of ["transcript", "messages", "journal", "restorePoints"]) assert.ok(Array.isArray(record[key]), key);
  });
}

const bytesOf = (value) => new TextEncoder().encode(JSON.stringify(value)).length;

for (const [index, record] of RECORDS.entries()) {
  test(`compaction #${index + 1} brings a record under the budget`, () => {
    const compacted = compactRecord(record, { maxBytes: 4000 });
    assert.ok(bytesOf(compacted) <= 4000, `${bytesOf(compacted)} bytes, ${compacted.messages.length} messages`);
    assert.deepEqual(normaliseRecord(compacted), compacted, "a compacted record is still a record");
  });
}

test("F15: compaction trims past 4 messages / 2 transcript entries and clips huge text under tight budgets", () => {
  const huge = normaliseRecord({
    transcript: repeat(6, () => ({ kind: "user", text: "x".repeat(4000) })),
    messages: repeat(12, () => ({ role: "user", content: "y".repeat(4000) })),
  });
  const tight = compactRecord(huge, { maxBytes: 1000 });
  assert.ok(bytesOf(tight) <= 1000, `expected <= 1000 bytes, got ${bytesOf(tight)}`);
  assert.ok(tight.messages.length <= 1);
  assert.ok(tight.transcript.length <= 1);

  const extreme = compactRecord(huge, { maxBytes: 100 });
  assert.equal(extreme.messages.length, 1);
  assert.equal(extreme.transcript.length, 1);
  assert.ok(bytesOf(extreme) < 600, `even below envelope floor, huge 4KB payloads are clipped (${bytesOf(extreme)} bytes)`);
});

for (const [index, record] of RECORDS.slice(0, 10).entries()) {
  test(`compaction #${index + 1} keeps the newest message rather than the oldest`, () => {
    const compacted = compactRecord(record, { maxBytes: 2000 });
    if (record.messages.length > 4 && compacted.messages.length <= 4) {
      const lastOriginal = String(record.messages.at(-1).content ?? "");
      assert.ok(compacted.messages.some((m) => String(m.content ?? "").startsWith(lastOriginal.slice(0, 20))), "the newest message went missing");
    }
  });
}

for (const [index, record] of RECORDS.slice(0, 10).entries()) {
  test(`the changelog for record #${index + 1} is a document, whatever the record holds`, () => {
    const markdown = formatChangelogMarkdown(record);
    assert.match(markdown, /^# /);
    assert.match(markdown, /^- \*\*Turns\*\*: \d+$/m);
    assert.match(markdown, /^- \*\*Changes\*\*: \d+$/m);
    assert.equal(markdown.includes("undefined"), false, markdown.slice(0, 120));
  });
}

// ─────────────────────────────────────────────────────── the envelope

const ENVELOPES = RECORDS.slice(0, 8);

for (const [index, record] of ENVELOPES.entries()) {
  test(`envelope #${index + 1} round-trips with a passphrase and keeps the transcript`, async () => {
    const envelope = await encryptEnvelope(record, { passphrase: "pw" });
    const back = await decryptEnvelope(envelope, { passphrase: "pw" });
    assert.equal(back.title, record.title);
    assert.equal(back.transcript.length, record.transcript.length);
    assert.deepEqual(back.transcript.map((e) => e.text), record.transcript.map((e) => e.text));
  });
}

for (const [index, record] of ENVELOPES.entries()) {
  test(`envelope #${index + 1} carries no title and no prose in the clear`, async () => {
    const envelope = await encryptEnvelope({ ...record, title: "Quarterly-Restructure-Plan" }, { passphrase: "pw" });
    const clear = JSON.stringify({ ...envelope, ct: undefined, iv: undefined, salt: undefined });
    assert.equal(clear.includes("Quarterly-Restructure-Plan"), false);
    for (const entry of record.transcript) {
      const text = String(entry.text ?? "").trim();
      if (text.length > 12) assert.equal(clear.includes(text), false, text.slice(0, 40));
    }
  });
}

for (const [index, record] of ENVELOPES.entries()) {
  test(`envelope #${index + 1} keeps only counts in its clear metadata`, async () => {
    const envelope = await encryptEnvelope(record);
    assert.deepEqual(Object.keys(envelope.meta).sort(), [
      "changes",
      "createdAt",
      "docId",
      "host",
      "id",
      "turns",
      "updatedAt",
    ]);
    assert.equal(envelope.meta.turns, record.transcript.filter((e) => e.kind === "user").length);
    assert.equal(envelope.meta.changes, record.journal.length);
  });
}
