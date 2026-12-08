// Conversation history at rest.
//
// Two storage layers, both encrypted: on-device IndexedDB with a per-install random key,
// and optional hidden document metadata with either an automatic key or a passphrase. The
// claim being tested is the one a person cares about — a saved conversation is unreadable
// without the key, and its envelope indexes nothing about its content.

import assert from "node:assert/strict";
import test from "node:test";
import {
  DOC_SETTINGS_KEY,
  HISTORY_SCHEMA,
  IDB_NAME,
  compactRecord,
  decryptEnvelope,
  deriveTitle,
  encryptEnvelope,
  exportHistoryJson,
  formatChangelogMarkdown,
  generateLocalKeyBytes,
  importHistoryJson,
  makeConversationId,
  normaliseRecord,
} from "../src/core/history.js";

// ─────────────────────────────────────────────────────── identifiers

test("a conversation id is unique per call and says what it is", () => {
  const first = makeConversationId();
  assert.notEqual(first, makeConversationId());
  assert.match(first, /^conv_[a-z0-9]+_[0-9a-f]{12}$/);
});

test("the schema and storage keys are stable strings", () => {
  assert.equal(HISTORY_SCHEMA, "llm-office.history.v1");
  assert.equal(DOC_SETTINGS_KEY, HISTORY_SCHEMA);
  assert.equal(IDB_NAME, "llm-office-history");
});

test("a local key is 256 bits of randomness", () => {
  const key = generateLocalKeyBytes();
  assert.equal(key.length, 32);
  assert.notDeepEqual([...key], [...generateLocalKeyBytes()]);
});

// ─────────────────────────────────────────────────────── titles

test("a conversation is titled by what the user first asked", () => {
  assert.equal(deriveTitle([{ kind: "user", rawPrompt: "Hello there   friend" }]), "Hello there friend");
});

test("the raw prompt wins over the rewritten one", () => {
  assert.equal(deriveTitle([{ kind: "user", rawPrompt: "as typed", text: "rewritten" }]), "as typed");
});

test("a conversation with no user turn is titled as untitled", () => {
  assert.equal(deriveTitle([]), "Untitled conversation");
});

test("a long first prompt is clipped to fit a title", () => {
  assert.equal(deriveTitle([{ kind: "user", text: "x".repeat(200) }]).length, 72);
});

// ─────────────────────────────────────────────────────── the record

test("a record is normalised to the shape the store expects", () => {
  const record = normaliseRecord({ transcript: [{ kind: "user", text: "hi" }] });
  assert.equal(record.host, "office");
  assert.equal(record.docId, "unknown");
  assert.equal(record.mode, "read-only");
  assert.deepEqual(record.messages, []);
  assert.match(record.id, /^conv_/);
});

test("a title is derived when none was given, and kept when one was", () => {
  const derived = normaliseRecord({ transcript: [{ kind: "user", text: "Name this" }] });
  assert.equal(derived.title, "Name this");
  assert.equal(normaliseRecord({ title: "Mine" }).title, "Mine");
});

test("a step's preview is clipped, so a plan does not become a transcript", () => {
  const record = normaliseRecord({
    transcript: [{ kind: "assistant", steps: [{ name: "excel.read_range", preview: "p".repeat(400) }] }],
  });
  assert.equal(record.transcript[0].steps[0].preview.length, 180);
});

test("a step defaults to done, and keeps its duration when it has one", () => {
  const record = normaliseRecord({ transcript: [{ kind: "assistant", steps: [{ name: "v", ms: 12 }] }] });
  assert.equal(record.transcript[0].steps[0].status, "done");
  assert.equal(record.transcript[0].steps[0].ms, 12);
});

test("a journal entry is normalised, keeping the audit fields", () => {
  const [entry] = normaliseRecord({ journal: [{ id: "c1", verb: "excel.write_range", preview: "w" }] }).journal;
  assert.equal(entry.changeId, "c1");
  assert.equal(entry.risk, "overwrite");
  assert.equal(entry.reverted, false);
});

test("a stored record never carries a megabyte of base64", () => {
  const record = normaliseRecord({
    messages: [{ role: "user", content: [{ type: "image_url", image_url: { url: "data:image/png;base64,AAAA" } }] }],
  });
  assert.deepEqual(record.messages[0].content[0], { type: "text", text: "[image omitted in saved history]" });
});

test("restore points are normalised with their change ids", () => {
  const [point] = normaliseRecord({ restorePoints: [{ id: "rp", changeIds: ["a", 2] }] }).restorePoints;
  assert.deepEqual(point.changeIds, ["a", "2"]);
  assert.equal(point.documentVersion, 0);
});

test("junk in the transcript and the journal is dropped rather than stored", () => {
  const record = normaliseRecord({ transcript: [null, "nope", { kind: "user" }], journal: [null, 3] });
  assert.equal(record.transcript.length, 1);
  assert.equal(record.journal.length, 0);
});

// ─────────────────────────────────────────────────────── compaction

test("a record that already fits is kept as it is", () => {
  const record = normaliseRecord({ transcript: [{ kind: "user", text: "hi" }] });
  const compacted = compactRecord(record, { maxBytes: 100_000 });
  assert.equal(compacted.transcript[0].text, "hi");
});

test("when a record is too big, long tool results are trimmed first", () => {
  const compacted = compactRecord(
    { messages: [{ role: "tool", content: "z".repeat(2000) }], transcript: [{ kind: "user", text: "hi" }] },
    { maxBytes: 1200 },
  );
  const parsed = JSON.parse(compacted.messages[0].content);
  assert.equal(parsed.truncated, true);
  assert.equal(parsed.note, "truncated in saved history");
});

test("a long thinking trace is trimmed after the tool results", () => {
  const compacted = compactRecord(
    { transcript: [{ kind: "assistant", text: "hi", thinking: "t".repeat(3000) }] },
    { maxBytes: 900 },
  );
  assert.ok(compacted.transcript[0].thinking.length <= 801);
});

test("inverse payloads are dropped before the transcript is", () => {
  const compacted = compactRecord(
    {
      transcript: [{ kind: "user", text: "keep me" }],
      journal: [{ changeId: "c1", verb: "v", inverse: { values: [[1, 2, 3]] } }],
    },
    { maxBytes: 400 },
  );
  assert.equal(compacted.journal[0].inverse, null);
  assert.equal(compacted.transcript[0].text, "keep me");
});

test("compaction never returns something that is not a record", () => {
  const compacted = compactRecord({}, { maxBytes: 10 });
  assert.match(compacted.id, /^conv_/);
  assert.ok(Array.isArray(compacted.transcript));
});

// ─────────────────────────────────────────────────────── the changelog

test("the changelog counts turns and changes, and lists each one", () => {
  const markdown = formatChangelogMarkdown({
    title: "T",
    transcript: [{ kind: "user", text: "hi" }],
    journal: [{ verb: "excel.write_range", preview: "Write B2", at: "2026-01-02T03:04:05.000Z" }],
  });
  assert.match(markdown, /^- \*\*Turns\*\*: 1$/m);
  assert.match(markdown, /^- \*\*Changes\*\*: 1$/m);
  assert.match(markdown, /`2026-01-02 03:04:05` \*\*excel\.write_range\*\* — Write B2/);
});

test("a reverted change is marked as reverted in the changelog", () => {
  const markdown = formatChangelogMarkdown({ journal: [{ verb: "v", preview: "p", reverted: true }] });
  assert.match(markdown, /~~\(reverted\)~~/);
});

test("a conversation with no edits says so rather than showing an empty heading", () => {
  const markdown = formatChangelogMarkdown({ title: "T" });
  assert.match(markdown, /_No document edits recorded in this conversation\._/);
  assert.ok(!markdown.includes("## Changelog"));
});

// ─────────────────────────────────────────────────────── the envelope

test("an envelope indexes nothing about the content it carries", async () => {
  const envelope = await encryptEnvelope(
    { title: "Quarterly-Restructure-Plan", transcript: [{ kind: "user", text: "Quarterly-Restructure-Plan" }] },
    { passphrase: "pw" },
  );
  const clear = JSON.stringify(envelope);
  assert.equal(clear.includes("Quarterly-Restructure-Plan"), false, "no title and no prompt in the clear");
  assert.deepEqual(Object.keys(envelope.meta).sort(), [
    "changes",
    "createdAt",
    "docId",
    "host",
    "id",
    "turns",
    "updatedAt",
  ]);
});

test("an envelope keeps only structural counts in its clear metadata", async () => {
  const envelope = await encryptEnvelope({
    title: "T",
    transcript: [{ kind: "user", text: "one" }, { kind: "user", text: "two" }, { kind: "assistant", text: "three" }],
    journal: [{ changeId: "c1", verb: "v" }],
  });
  assert.equal(envelope.meta.turns, 2);
  assert.equal(envelope.meta.changes, 1);
});

test("a passphrase envelope says how it was derived, and what it needs", async () => {
  const envelope = await encryptEnvelope({}, { passphrase: "pw" });
  assert.equal(envelope.schema, HISTORY_SCHEMA);
  assert.equal(envelope.alg, "AES-256-GCM");
  assert.equal(envelope.kdf, "pbkdf2-sha256");
  assert.ok(envelope.iterations >= 100_000);
  assert.ok(envelope.salt);
});

test("a passphrase envelope round-trips", async () => {
  const record = normaliseRecord({ title: "Round trip", transcript: [{ kind: "user", text: "hello" }] });
  const back = await decryptEnvelope(await encryptEnvelope(record, { passphrase: "pw" }), { passphrase: "pw" });
  assert.equal(back.title, "Round trip");
  assert.equal(back.transcript[0].text, "hello");
});

test("the wrong passphrase fails, and says it was the passphrase", async () => {
  const envelope = await encryptEnvelope({}, { passphrase: "pw" });
  await assert.rejects(() => decryptEnvelope(envelope, { passphrase: "nope" }), (err) => {
    assert.equal(err.code, "DECRYPT_FAILED");
    assert.match(err.message, /Incorrect passphrase or corrupted archive/);
    return true;
  });
});

test("a passphrase archive with no passphrase asks for one rather than failing obscurely", async () => {
  const envelope = await encryptEnvelope({}, { passphrase: "pw" });
  await assert.rejects(() => decryptEnvelope(envelope, {}), (err) => {
    assert.equal(err.code, "PASSPHRASE_REQUIRED");
    return true;
  });
});

test("the automatic key needs no passphrase and still round-trips", async () => {
  const envelope = await encryptEnvelope({ title: "Opaque" });
  assert.equal(envelope.kdf, "opaque-v1");
  assert.equal((await decryptEnvelope(envelope)).title, "Opaque");
});

test("a local-key envelope round-trips with the key it was made with", async () => {
  const key = generateLocalKeyBytes();
  const envelope = await encryptEnvelope({ title: "Local" }, { localKey: key });
  assert.equal(envelope.kdf, "local-key");
  assert.equal((await decryptEnvelope(envelope, { localKey: key })).title, "Local");
});

test("a local-key envelope without the key refuses instead of guessing", async () => {
  const envelope = await encryptEnvelope({}, { localKey: generateLocalKeyBytes() });
  await assert.rejects(() => decryptEnvelope(envelope, {}), (err) => {
    assert.equal(err.code, "LOCAL_KEY_REQUIRED");
    return true;
  });
});

test("a local-key envelope with the wrong key cannot be decrypted", async () => {
  const envelope = await encryptEnvelope({}, { localKey: generateLocalKeyBytes() });
  await assert.rejects(() => decryptEnvelope(envelope, { localKey: generateLocalKeyBytes() }), (err) => {
    assert.equal(err.code, "DECRYPT_FAILED");
    return true;
  });
});

test("something that is not an archive is refused by its schema", async () => {
  await assert.rejects(() => decryptEnvelope({ schema: "something-else" }), /Not a valid llm-office\.history\.v1 archive/);
  await assert.rejects(() => decryptEnvelope(null), /Not a valid/);
});

test("a malformed envelope is refused before any decryption is attempted", async () => {
  await assert.rejects(() => decryptEnvelope({ schema: HISTORY_SCHEMA, alg: "AES-256-GCM" }), /malformed/);
  await assert.rejects(() => decryptEnvelope({ schema: HISTORY_SCHEMA, alg: "rot13", iv: "a", ct: "b" }), /malformed/);
});

test("an unknown key derivation is named in the refusal", async () => {
  await assert.rejects(
    () => decryptEnvelope({ schema: HISTORY_SCHEMA, alg: "AES-256-GCM", kdf: "magic", iv: "a", ct: "b" }),
    /Unsupported encryption mode/,
  );
});

// ─────────────────────────────────────────────────────── export and import

test("a conversation can be exported to a file and read back", async () => {
  const file = await exportHistoryJson({ title: "Exported", transcript: [{ kind: "user", text: "hi" }] }, { passphrase: "pw" });
  assert.match(file, /\n$/);
  assert.equal((await importHistoryJson(file, { passphrase: "pw" })).title, "Exported");
});

test("an exported file is JSON an editor could read", async () => {
  const file = await exportHistoryJson({ title: "T" });
  assert.doesNotThrow(() => JSON.parse(file));
});

test("an empty file is its own error, because it is the wrong thing entirely", async () => {
  await assert.rejects(() => importHistoryJson("   "), /History file is empty\./);
});

test("a file that is not JSON says so plainly", async () => {
  await assert.rejects(() => importHistoryJson("{nope"), /That is not valid JSON\./);
});

test("a JSON file that is not an archive is refused as the wrong shape", async () => {
  await assert.rejects(() => importHistoryJson("123"), /must be a JSON object/);
  await assert.rejects(() => importHistoryJson("null"), /must be a JSON object/);
});

test("an import can be given an already-parsed object", async () => {
  const envelope = await encryptEnvelope({ title: "Parsed" });
  assert.equal((await importHistoryJson(envelope)).title, "Parsed");
});
