// Encrypted conversation history & changelog persistence — zero external dependencies.
//
// Uses the browser & Node.js built-in Web Crypto API (`crypto.subtle`, AES-256-GCM +
// PBKDF2-HMAC-SHA256) so conversations and edit changelogs are never stored in plaintext
// at rest (defeating Spotlight, grep, and casual file inspection) without pulling in any
// third-party crypto library.
//
// Two storage layers (never touching localStorage, which stays reserved for settings):
//   1. On-device IndexedDB (`llm-office-history`) encrypted with a per-install random
//      256-bit AES-GCM key (default — stays strictly on this machine, never leaks when
//      a workbook/document/deck is emailed).
//   2. Opt-in hidden Office document metadata (`Office.context.document.settings` under
//      `llm-office.history.v1`), invisible in Excel/Word/PowerPoint canvases and printouts,
//      encrypted with either an automatic anti-indexing AES-256-GCM key (`opaque-v1`) or a
//      user-supplied passphrase (`pbkdf2-sha256`), with 1-click scrub before sharing.

export const HISTORY_SCHEMA = "llm-office.history.v1";
export const DOC_SETTINGS_KEY = "llm-office.history.v1";
export const IDB_NAME = "llm-office-history";
export const IDB_VERSION = 1;

const OPAQUE_DOMAIN = "llm-office::history::opaque-v1";
const PBKDF2_ITERATIONS = 150_000;
const MAX_DOC_METADATA_BYTES = 180_000;
const MAX_IDB_RECORD_BYTES = 800_000;

// ─────────────────────────────────────────────────────────────────── encoding

function bytesToBase64(bytes) {
  const arr = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let bin = "";
  const chunk = 0x8000;
  for (let i = 0; i < arr.length; i += chunk) {
    bin += String.fromCharCode(...arr.subarray(i, i + chunk));
  }
  return btoa(bin);
}

function base64ToBytes(b64) {
  const bin = atob(String(b64 ?? ""));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) out[i] = bin.charCodeAt(i);
  return out;
}

function getCrypto() {
  const c = globalThis.crypto;
  if (!c?.subtle || typeof c.getRandomValues !== "function") {
    throw new Error("Web Crypto API (crypto.subtle) is unavailable in this environment.");
  }
  return c;
}

function randomBytes(length) {
  const buf = new Uint8Array(length);
  getCrypto().getRandomValues(buf);
  return buf;
}

// ─────────────────────────────────────────────────────────────────── WebCrypto AES-256-GCM

async function deriveOpaqueKey(saltBytes) {
  const { subtle } = getCrypto();
  const domain = new TextEncoder().encode(OPAQUE_DOMAIN);
  const material = new Uint8Array(domain.length + saltBytes.length);
  material.set(domain, 0);
  material.set(saltBytes, domain.length);
  const digest = await subtle.digest("SHA-256", material);
  return subtle.importKey("raw", digest, { name: "AES-GCM" }, false, ["encrypt", "decrypt"]);
}

async function derivePassphraseKey(passphrase, saltBytes, iterations = PBKDF2_ITERATIONS) {
  const { subtle } = getCrypto();
  const raw = new TextEncoder().encode(String(passphrase));
  const baseKey = await subtle.importKey("raw", raw, "PBKDF2", false, ["deriveKey"]);
  return subtle.deriveKey(
    { name: "PBKDF2", salt: saltBytes, iterations, hash: "SHA-256" },
    baseKey,
    { name: "AES-GCM", length: 256 },
    false,
    ["encrypt", "decrypt"],
  );
}

async function importRawAesKey(rawBytes) {
  return getCrypto().subtle.importKey("raw", rawBytes, { name: "AES-GCM" }, false, ["encrypt", "decrypt"]);
}

/** Generate a fresh 256-bit random AES key (raw bytes) for at-rest local storage. */
export function generateLocalKeyBytes() {
  return randomBytes(32);
}

/**
 * Encrypt a conversation + changelog payload into an opaque JSON envelope.
 * Note: `envelope.meta` intentionally stores ONLY structural counts/ids/timestamps —
 * never titles, prompts, or document text — so disk indexers cannot index any content.
 */
export async function encryptEnvelope(record, { passphrase = "", localKey = null } = {}) {
  const { subtle } = getCrypto();
  const clean = normaliseRecord(record);
  const plaintext = new TextEncoder().encode(JSON.stringify(clean));
  const iv = randomBytes(12);
  let kdf;
  let salt = null;
  let iterations = null;
  let key;

  if (passphrase) {
    kdf = "pbkdf2-sha256";
    salt = randomBytes(16);
    iterations = PBKDF2_ITERATIONS;
    key = await derivePassphraseKey(passphrase, salt, iterations);
  } else if (localKey) {
    kdf = "local-key";
    key = localKey instanceof Uint8Array ? await importRawAesKey(localKey) : localKey;
  } else {
    kdf = "opaque-v1";
    salt = randomBytes(16);
    key = await deriveOpaqueKey(salt);
  }

  const encrypted = await subtle.encrypt({ name: "AES-GCM", iv }, key, plaintext);
  return {
    schema: HISTORY_SCHEMA,
    alg: "AES-256-GCM",
    kdf,
    ...(iterations ? { iterations } : {}),
    ...(salt ? { salt: bytesToBase64(salt) } : {}),
    iv: bytesToBase64(iv),
    ct: bytesToBase64(new Uint8Array(encrypted)),
    meta: {
      id: clean.id,
      host: clean.host,
      docId: clean.docId,
      createdAt: clean.createdAt,
      updatedAt: clean.updatedAt,
      turns: clean.transcript.filter((t) => t.kind === "user").length,
      changes: clean.journal.length,
    },
  };
}

/**
 * Decrypt an encrypted `llm-office.history.v1` envelope back into a conversation record.
 * Throws an Error with `.code = "PASSPHRASE_REQUIRED"` or `"DECRYPT_FAILED"` on mismatch.
 */
export async function decryptEnvelope(envelope, { passphrase = "", localKey = null } = {}) {
  if (!envelope || typeof envelope !== "object" || envelope.schema !== HISTORY_SCHEMA) {
    throw new Error(`Not a valid ${HISTORY_SCHEMA} archive.`);
  }
  if (envelope.alg !== "AES-256-GCM" || !envelope.iv || !envelope.ct) {
    throw new Error("Encrypted history envelope is malformed.");
  }

  let key;
  if (envelope.kdf === "pbkdf2-sha256") {
    if (!passphrase) {
      const err = new Error("This conversation archive is locked with a passphrase.");
      err.code = "PASSPHRASE_REQUIRED";
      throw err;
    }
    const iters = Number(envelope.iterations) || PBKDF2_ITERATIONS;
    key = await derivePassphraseKey(passphrase, base64ToBytes(envelope.salt), iters);
  } else if (envelope.kdf === "local-key") {
    if (!localKey) {
      const err = new Error("Local encryption key is required to read this record.");
      err.code = "LOCAL_KEY_REQUIRED";
      throw err;
    }
    key = localKey instanceof Uint8Array ? await importRawAesKey(localKey) : localKey;
  } else if (envelope.kdf === "opaque-v1") {
    key = await deriveOpaqueKey(base64ToBytes(envelope.salt));
  } else {
    throw new Error(`Unsupported encryption mode “${envelope.kdf}”.`);
  }

  let plainBuf;
  try {
    plainBuf = await getCrypto().subtle.decrypt(
      { name: "AES-GCM", iv: base64ToBytes(envelope.iv) },
      key,
      base64ToBytes(envelope.ct),
    );
  } catch {
    const err = new Error(envelope.kdf === "pbkdf2-sha256" ? "Incorrect passphrase or corrupted archive." : "History archive could not be decrypted (corrupted or wrong key).");
    err.code = "DECRYPT_FAILED";
    throw err;
  }

  try {
    return normaliseRecord(JSON.parse(new TextDecoder().decode(plainBuf)));
  } catch {
    const err = new Error("Decrypted history payload is not valid JSON.");
    err.code = "DECRYPT_FAILED";
    throw err;
  }
}

// ─────────────────────────────────────────────────────────────────── record model & compaction

export function makeConversationId() {
  const bytes = randomBytes(6);
  const hex = [...bytes].map((b) => b.toString(16).padStart(2, "0")).join("");
  return `conv_${Date.now().toString(36)}_${hex}`;
}

function stripLargeImages(value) {
  if (!value || typeof value !== "object") return value;
  if (Array.isArray(value)) return value.map(stripLargeImages);
  const out = {};
  for (const [k, v] of Object.entries(value)) {
    if (k === "image_url" && v && typeof v === "object" && typeof v.url === "string" && v.url.startsWith("data:")) {
      out[k] = { url: "[image omitted in saved history]" };
      continue;
    }
    if (k === "base64" && typeof v === "string" && v.length > 512) {
      out[k] = "[omitted]";
      continue;
    }
    out[k] = stripLargeImages(v);
  }
  return out;
}

function clipText(text, max) {
  const s = String(text ?? "");
  return s.length <= max ? s : `${s.slice(0, max - 1)}…`;
}

export function deriveTitle(transcript = []) {
  const firstUser = transcript.find((e) => e && e.kind === "user" && (e.rawPrompt || e.text));
  const raw = String(firstUser?.rawPrompt || firstUser?.text || "Untitled conversation").replace(/\s+/g, " ").trim();
  return clipText(raw, 72);
}

/** Normalise a conversation + changelog snapshot to a clean, serialisable object. */
export function normaliseRecord(raw = {}) {
  const now = new Date().toISOString();
  const transcript = Array.isArray(raw.transcript)
    ? raw.transcript
        .filter((e) => e && typeof e === "object")
        .map((e) => ({
          kind: String(e.kind ?? "assistant"),
          text: String(e.text ?? ""),
          ...(e.rawPrompt ? { rawPrompt: String(e.rawPrompt) } : {}),
          ...(e.thinking ? { thinking: String(e.thinking) } : {}),
          ...(typeof e.thinkingMs === "number" ? { thinkingMs: e.thinkingMs } : {}),
          ...(typeof e.durationMs === "number" ? { durationMs: e.durationMs } : {}),
          ...(Array.isArray(e.steps) && e.steps.length
            ? {
                steps: e.steps.map((s) => ({
                  id: s.id ?? null,
                  name: String(s.name ?? ""),
                  status: String(s.status ?? "done"),
                  ms: typeof s.ms === "number" ? s.ms : null,
                  preview: s.preview ? clipText(s.preview, 180) : "",
                })),
              }
            : {}),
        }))
    : [];

  const messages = Array.isArray(raw.messages) ? stripLargeImages(raw.messages) : [];

  const journal = Array.isArray(raw.journal)
    ? raw.journal
        .filter((j) => j && typeof j === "object")
        .map((j) => ({
          changeId: String(j.changeId ?? j.id ?? ""),
          setId: j.setId ?? null,
          turnIndex: Number(j.turnIndex ?? 0) || 0,
          verb: String(j.verb ?? ""),
          preview: String(j.preview ?? j.verb ?? ""),
          why: String(j.why ?? ""),
          risk: String(j.risk ?? "overwrite"),
          tracked: Boolean(j.tracked),
          reverted: Boolean(j.reverted),
          at: j.at || now,
          inverse: j.inverse !== undefined ? stripLargeImages(j.inverse) : null,
        }))
    : [];

  const restorePoints = Array.isArray(raw.restorePoints)
    ? raw.restorePoints
        .filter((rp) => rp && typeof rp === "object")
        .map((rp) => ({
          id: String(rp.id ?? ""),
          at: rp.at || now,
          turnIndex: Number(rp.turnIndex ?? 0) || 0,
          messageCount: Number(rp.messageCount ?? 0) || 0,
          changeIds: Array.isArray(rp.changeIds) ? rp.changeIds.map(String) : [],
          documentVersion: Number(rp.documentVersion ?? 0) || 0,
        }))
    : [];

  return {
    id: String(raw.id || makeConversationId()),
    title: String(raw.title || deriveTitle(transcript)).slice(0, 120),
    host: String(raw.host || "office"),
    docId: String(raw.docId || "unknown"),
    createdAt: String(raw.createdAt || now),
    updatedAt: String(raw.updatedAt || now),
    mode: String(raw.mode || "read-only"),
    transcript,
    messages,
    journal,
    restorePoints,
  };
}

/**
 * Trim oversized tool results or oldest message payloads so a record fits cleanly within
 * `maxBytes` (critical for Office.context.document.settings' ~2 MB ceiling).
 * The human-readable transcript and full changelog are kept intact as long as possible.
 */
export function compactRecord(record, { maxBytes = MAX_IDB_RECORD_BYTES } = {}) {
  const copy = normaliseRecord(record);
  const sizeOf = (obj) => new TextEncoder().encode(JSON.stringify(obj)).length;
  if (sizeOf(copy) <= maxBytes) return copy;

  // 1. Trim verbose tool-role responses in LLM `messages` first (largest consumer of bytes).
  copy.messages = copy.messages.map((m) => {
    if (m?.role === "tool" && typeof m.content === "string" && m.content.length > 600) {
      return { ...m, content: `${m.content.slice(0, 560)}… [truncated in saved history]` };
    }
    return m;
  });
  if (sizeOf(copy) <= maxBytes) return copy;

  // 2. Trim verbose thinking traces.
  copy.transcript = copy.transcript.map((e) => (e.thinking && e.thinking.length > 800 ? { ...e, thinking: clipText(e.thinking, 800) } : e));
  if (sizeOf(copy) <= maxBytes) return copy;

  // 3. Drop raw inverse payloads from older journal entries while keeping full audit log text.
  copy.journal = copy.journal.map((j) => ({ ...j, inverse: null }));
  if (sizeOf(copy) <= maxBytes) return copy;

  // 4. Keep the most recent LLM message rounds if still over budget.
  while (copy.messages.length > 4 && sizeOf(copy) > maxBytes) {
    copy.messages.splice(0, 2);
  }
  // 5. Keep the most recent transcript entries.
  while (copy.transcript.length > 2 && sizeOf(copy) > maxBytes) {
    copy.transcript.shift();
  }
  // 6. Past the soft floor: drop down to the single newest message / transcript entry
  // and clip oversized text payloads so one giant exchange cannot blow a store's quota.
  while (copy.messages.length > 1 && sizeOf(copy) > maxBytes) {
    copy.messages.shift();
  }
  while (copy.transcript.length > 1 && sizeOf(copy) > maxBytes) {
    copy.transcript.shift();
  }
  if (sizeOf(copy) > maxBytes) {
    for (const cap of [800, 240, 80, 24]) {
      if (sizeOf(copy) <= maxBytes) break;
      copy.messages = copy.messages.map((m) =>
        typeof m?.content === "string" && m.content.length > cap ? { ...m, content: clipText(m.content, cap) } : m,
      );
      copy.transcript = copy.transcript.map((e) => ({
        ...e,
        ...(e.text && e.text.length > cap ? { text: clipText(e.text, cap) } : {}),
        ...(e.thinking ? { thinking: "" } : {}),
        ...(e.rawPrompt && e.rawPrompt.length > cap ? { rawPrompt: clipText(e.rawPrompt, cap) } : {}),
      }));
    }
  }
  return copy;
}

/** Render a clean Markdown changelog for copying, auditing, or CLI viewing. */
export function formatChangelogMarkdown(record) {
  const r = normaliseRecord(record);
  const lines = [
    `# ${r.title}`,
    "",
    `- **Host**: ${r.host}`,
    `- **Updated**: ${r.updatedAt}`,
    `- **Turns**: ${r.transcript.filter((t) => t.kind === "user").length}`,
    `- **Changes**: ${r.journal.length}`,
    "",
  ];
  if (!r.journal.length) {
    lines.push("_No document edits recorded in this conversation._");
    return lines.join("\n");
  }
  lines.push("## Changelog", "");
  for (const item of r.journal) {
    const stamp = item.at ? String(item.at).replace("T", " ").slice(0, 19) : "";
    const status = item.reverted ? " ~~(reverted)~~" : "";
    lines.push(`- \`${stamp}\` **${item.verb}** — ${item.preview}${status}`);
  }
  return lines.join("\n");
}

// ─────────────────────────────────────────────────────────────────── portable JSON file export/import

export async function exportHistoryJson(record, { passphrase = "" } = {}) {
  const compacted = compactRecord(record, { maxBytes: MAX_IDB_RECORD_BYTES });
  const env = await encryptEnvelope(compacted, { passphrase });
  return `${JSON.stringify(env, null, 2)}\n`;
}

export async function importHistoryJson(raw, { passphrase = "" } = {}) {
  let parsed = raw;
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    if (!trimmed) throw new Error("History file is empty.");
    try {
      parsed = JSON.parse(trimmed);
    } catch {
      throw new Error("That is not valid JSON.");
    }
  }
  if (!parsed || typeof parsed !== "object") throw new Error("History archive must be a JSON object.");
  return decryptEnvelope(parsed, { passphrase });
}

// ─────────────────────────────────────────────────────────────────── 1. On-device IndexedDB store

function idbRequest(req) {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error("IndexedDB request failed"));
  });
}

function idbTxDone(tx) {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error || new Error("IndexedDB transaction failed"));
    tx.onabort = () => reject(tx.error || new Error("IndexedDB transaction aborted"));
  });
}

/**
 * On-device encrypted conversation & changelog store backed by IndexedDB (never touches
 * localStorage). Automatically falls back to an in-memory encrypted map if IndexedDB is
 * unavailable or blocked by a strict WebView sandbox.
 */
export function createLocalHistoryStore({ indexedDB = globalThis.indexedDB } = {}) {
  let dbPromise = null;
  let localKeyPromise = null;
  const memEnvelopes = new Map();
  let memKeyBytes = null;
  let persistent = Boolean(indexedDB && typeof indexedDB.open === "function");

  async function openDb() {
    if (!persistent) return null;
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        try {
          const req = indexedDB.open(IDB_NAME, IDB_VERSION);
          req.onupgradeneeded = () => {
            const db = req.result;
            if (!db.objectStoreNames.contains("meta")) db.createObjectStore("meta", { keyPath: "key" });
            if (!db.objectStoreNames.contains("conversations")) {
              const store = db.createObjectStore("conversations", { keyPath: "id" });
              store.createIndex("docId", "docId", { unique: false });
              store.createIndex("updatedAt", "updatedAt", { unique: false });
            }
          };
          req.onsuccess = () => resolve(req.result);
          req.onerror = () => reject(req.error || new Error("IndexedDB open failed"));
        } catch (err) {
          reject(err);
        }
      }).catch(() => {
        persistent = false;
        return null;
      });
    }
    return dbPromise;
  }

  async function getLocalKey() {
    if (localKeyPromise) return localKeyPromise;
    localKeyPromise = (async () => {
      const db = await openDb();
      if (!db) {
        if (!memKeyBytes) memKeyBytes = generateLocalKeyBytes();
        return memKeyBytes;
      }
      const txRead = db.transaction("meta", "readonly");
      const existing = await idbRequest(txRead.objectStore("meta").get("aes-key"));
      if (existing?.b64) return base64ToBytes(existing.b64);
      const fresh = generateLocalKeyBytes();
      const txWrite = db.transaction("meta", "readwrite");
      txWrite.objectStore("meta").put({ key: "aes-key", b64: bytesToBase64(fresh) });
      await idbTxDone(txWrite);
      return fresh;
    })();
    return localKeyPromise;
  }

  async function save(record) {
    const compacted = compactRecord(record, { maxBytes: MAX_IDB_RECORD_BYTES });
    const localKey = await getLocalKey();
    const envelope = await encryptEnvelope(compacted, { localKey });
    const row = {
      id: compacted.id,
      docId: compacted.docId,
      host: compacted.host,
      updatedAt: compacted.updatedAt,
      envelope,
    };
    const db = await openDb();
    if (!db) {
      memEnvelopes.set(row.id, row);
      return { id: row.id, persistent: false };
    }
    const tx = db.transaction("conversations", "readwrite");
    tx.objectStore("conversations").put(row);
    await idbTxDone(tx);
    return { id: row.id, persistent: true };
  }

  async function load(id) {
    const localKey = await getLocalKey();
    const db = await openDb();
    let row;
    if (!db) {
      row = memEnvelopes.get(id) ?? null;
    } else {
      const tx = db.transaction("conversations", "readonly");
      row = await idbRequest(tx.objectStore("conversations").get(id));
    }
    if (!row?.envelope) return null;
    return decryptEnvelope(row.envelope, { localKey });
  }

  async function list({ docId = null, host = null, limit = 50 } = {}) {
    const localKey = await getLocalKey();
    const db = await openDb();
    let rows = [];
    if (!db) {
      rows = [...memEnvelopes.values()];
    } else {
      const tx = db.transaction("conversations", "readonly");
      rows = await idbRequest(tx.objectStore("conversations").getAll());
    }
    const filtered = rows
      .filter((r) => (!docId || r.docId === docId) && (!host || r.host === host))
      .sort((a, b) => String(b.updatedAt || "").localeCompare(String(a.updatedAt || "")))
      .slice(0, limit);

    const summaries = [];
    for (const row of filtered) {
      const meta = row.envelope?.meta || {};
      let title = "Encrypted conversation";
      try {
        const rec = await decryptEnvelope(row.envelope, { localKey });
        title = rec.title;
      } catch {
        /* keep fallback title if key changed */
      }
      summaries.push({
        id: row.id,
        title,
        docId: row.docId,
        host: row.host,
        updatedAt: row.updatedAt,
        turns: meta.turns ?? 0,
        changes: meta.changes ?? 0,
      });
    }
    return summaries;
  }

  async function remove(id) {
    const db = await openDb();
    if (!db) {
      memEnvelopes.delete(id);
      return;
    }
    const tx = db.transaction("conversations", "readwrite");
    tx.objectStore("conversations").delete(id);
    await idbTxDone(tx);
  }

  async function clearAll() {
    memEnvelopes.clear();
    const db = await openDb();
    if (!db) return;
    const tx = db.transaction("conversations", "readwrite");
    tx.objectStore("conversations").clear();
    await idbTxDone(tx);
  }

  return {
    isPersistent: () => persistent,
    save,
    load,
    list,
    remove,
    clearAll,
  };
}

// ─────────────────────────────────────────────────────────────────── 2. Hidden Office document metadata store

function saveDocumentSettingsAsync(settingsObj) {
  return new Promise((resolve, reject) => {
    settingsObj.saveAsync((result) => {
      if (result?.status === "succeeded" || result?.status === 0 || !result?.error) resolve();
      else reject(new Error(result.error?.message || "Failed to save hidden document metadata."));
    });
  });
}

/**
 * Opt-in hidden Office document metadata store backed by `Office.context.document.settings`.
 * Works across Excel, Word, and PowerPoint without appearing in the document canvas,
 * printouts, or Properties dialog. Every payload is AES-256-GCM encrypted before writing.
 */
export function createDocumentMetadataStore({ office = globalThis.Office } = {}) {
  const settingsObj = () => office?.context?.document?.settings ?? null;

  function isSupported() {
    const s = settingsObj();
    return Boolean(s && typeof s.get === "function" && typeof s.set === "function" && typeof s.saveAsync === "function");
  }

  function peek() {
    const s = settingsObj();
    if (!s) return { present: false, locked: false, meta: null };
    let raw = null;
    try {
      raw = s.get(DOC_SETTINGS_KEY);
    } catch {
      return { present: false, locked: false, meta: null };
    }
    if (!raw) return { present: false, locked: false, meta: null };
    const env = typeof raw === "string" ? safeJsonParse(raw) : raw;
    if (!env || env.schema !== HISTORY_SCHEMA) return { present: false, locked: false, meta: null };
    return {
      present: true,
      locked: env.kdf === "pbkdf2-sha256",
      meta: env.meta ?? null,
    };
  }

  async function save(record, { passphrase = "" } = {}) {
    const s = settingsObj();
    if (!isSupported()) throw new Error("Hidden document metadata is not available outside an Office document.");
    const compacted = compactRecord(record, { maxBytes: MAX_DOC_METADATA_BYTES });
    const env = await encryptEnvelope(compacted, { passphrase });
    s.set(DOC_SETTINGS_KEY, JSON.stringify(env));
    await saveDocumentSettingsAsync(s);
    return { meta: env.meta, locked: env.kdf === "pbkdf2-sha256" };
  }

  async function load({ passphrase = "" } = {}) {
    const s = settingsObj();
    if (!isSupported()) return null;
    const raw = s.get(DOC_SETTINGS_KEY);
    if (!raw) return null;
    const env = typeof raw === "string" ? safeJsonParse(raw) : raw;
    if (!env || env.schema !== HISTORY_SCHEMA) return null;
    return decryptEnvelope(env, { passphrase });
  }

  async function scrub() {
    const s = settingsObj();
    if (!isSupported()) return false;
    const had = Boolean(s.get(DOC_SETTINGS_KEY));
    if (typeof s.remove === "function") s.remove(DOC_SETTINGS_KEY);
    else s.set(DOC_SETTINGS_KEY, null);
    await saveDocumentSettingsAsync(s);
    return had;
  }

  return { isSupported, peek, save, load, scrub };
}

function safeJsonParse(text) {
  try {
    return JSON.parse(text);
  } catch {
    return null;
  }
}
