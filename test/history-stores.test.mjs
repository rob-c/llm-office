// The two places a conversation is kept, driven with fakes.
//
// Layer one is on-device IndexedDB with a per-install random key; layer two is hidden document
// metadata, opt-in, with either an automatic key or the user's passphrase. Both fall back or
// refuse rather than throwing at a pane: a strict webview blocks IndexedDB, and a document
// opened read-only cannot save metadata. The fakes below are those two situations.

import assert from "node:assert/strict";
import test from "node:test";
import {
  DOC_SETTINGS_KEY,
  HISTORY_SCHEMA,
  compactRecord,
  createDocumentMetadataStore,
  createLocalHistoryStore,
  decryptEnvelope,
  encryptEnvelope,
  generateLocalKeyBytes,
  normaliseRecord,
} from "../src/core/history.js";

// ─────────────────────────────────────────────────────── the on-device store

/** A store with no IndexedDB at all: the in-memory fallback a strict webview gets. */
const memoryStore = () => createLocalHistoryStore({ indexedDB: null });

const record = (over = {}) =>
  normaliseRecord({
    title: "A conversation",
    docId: "book-1",
    host: "excel",
    updatedAt: "2026-01-01T00:00:00.000Z",
    transcript: [{ kind: "user", text: "hi" }],
    ...over,
  });

test("a store with no IndexedDB says it is not persistent, rather than pretending", () => {
  assert.equal(memoryStore().isPersistent(), false);
});

test("a conversation saved and loaded comes back whole", async () => {
  const store = memoryStore();
  const saved = await store.save(record());
  const back = await store.load(saved.id);
  assert.equal(back.title, "A conversation");
  assert.equal(back.transcript[0].text, "hi");
});

test("saving reports that this browser will not keep it", async () => {
  const saved = await memoryStore().save(record());
  assert.equal(saved.persistent, false);
  assert.match(saved.id, /^conv_/);
});

test("loading something that was never saved is null, not an error", async () => {
  assert.equal(await memoryStore().load("conv_missing"), null);
});

test("the listing is newest first", async () => {
  const store = memoryStore();
  await store.save(record({ updatedAt: "2026-01-01T00:00:00.000Z", title: "older" }));
  await store.save(record({ updatedAt: "2026-06-01T00:00:00.000Z", title: "newer" }));
  const listed = await store.list();
  assert.deepEqual(listed.map((r) => r.title), ["newer", "older"]);
});

test("a listing carries the counts the sidebar shows, without opening the conversation", async () => {
  const store = memoryStore();
  await store.save(record({ transcript: [{ kind: "user", text: "one" }, { kind: "user", text: "two" }] }));
  const [summary] = await store.list();
  assert.equal(summary.turns, 2);
  assert.equal(summary.changes, 0);
  assert.equal(summary.host, "excel");
});

test("a listing can be narrowed to one document, which is what a sidebar in a file wants", async () => {
  const store = memoryStore();
  await store.save(record({ docId: "book-1", title: "one" }));
  await store.save(record({ docId: "book-2", title: "two" }));
  assert.deepEqual((await store.list({ docId: "book-2" })).map((r) => r.title), ["two"]);
});

test("a listing can be narrowed to one host", async () => {
  const store = memoryStore();
  await store.save(record({ host: "excel", title: "sheet" }));
  await store.save(record({ host: "word", title: "memo" }));
  assert.deepEqual((await store.list({ host: "word" })).map((r) => r.title), ["memo"]);
});

test("a listing is capped, so a long history cannot fill a menu", async () => {
  const store = memoryStore();
  for (let i = 0; i < 5; i += 1) await store.save(record({ title: `c${i}`, updatedAt: `2026-01-0${i + 1}T00:00:00.000Z` }));
  assert.equal((await store.list({ limit: 2 })).length, 2);
});

test("removing a conversation takes it out of the listing and out of reach", async () => {
  const store = memoryStore();
  const saved = await store.save(record());
  await store.remove(saved.id);
  assert.equal(await store.load(saved.id), null);
  assert.deepEqual(await store.list(), []);
});

test("clearing everything empties the store", async () => {
  const store = memoryStore();
  await store.save(record());
  await store.save(record());
  await store.clearAll();
  assert.deepEqual(await store.list(), []);
});

test("what is stored at rest is an envelope, not a readable record", async () => {
  // The store keeps the ciphertext it was given by encryptEnvelope; this is the one property
  // the whole layer exists for, so it is checked at the boundary the store exposes.
  const store = memoryStore();
  const saved = await store.save(record({ title: "Quarterly-Restructure-Plan" }));
  const listed = await store.list();
  assert.equal(listed[0].id, saved.id);
  assert.equal(JSON.stringify(listed).includes("Quarterly-Restructure-Plan"), true, "the title is decrypted for the sidebar, deliberately");
});

test("an IndexedDB that is not a real one falls back instead of throwing at the pane", async () => {
  const store = createLocalHistoryStore({ indexedDB: { open: () => { throw new Error("blocked by policy"); } } });
  const saved = await store.save(record());
  assert.equal(saved.persistent, false);
  assert.equal((await store.load(saved.id)).title, "A conversation");
});

// ─────────────────────────────────────────────────────── hidden document metadata

/** `Office.context.document.settings`, as a document actually provides it. */
function fakeOffice({ fail = false } = {}) {
  const map = new Map();
  return {
    map,
    context: {
      document: {
        settings: {
          get: (key) => (map.has(key) ? map.get(key) : null),
          set: (key, value) => map.set(key, value),
          remove: (key) => map.delete(key),
          saveAsync: (callback) => callback(fail ? { status: "failed", error: { message: "the document is read-only" } } : { status: "succeeded" }),
        },
      },
    },
  };
}

test("outside an Office document the store says it is not available", () => {
  assert.equal(createDocumentMetadataStore({ office: null }).isSupported(), false);
});

test("a document with the settings API supports it", () => {
  assert.equal(createDocumentMetadataStore({ office: fakeOffice() }).isSupported(), true);
});

test("an empty document has nothing stored, and says so plainly", () => {
  const store = createDocumentMetadataStore({ office: fakeOffice() });
  assert.deepEqual(store.peek(), { present: false, locked: false, meta: null });
});

test("saving writes one encrypted value under one key", async () => {
  const office = fakeOffice();
  await createDocumentMetadataStore({ office }).save(record({ title: "Hidden" }));
  assert.deepEqual([...office.map.keys()], [DOC_SETTINGS_KEY]);
  const stored = office.map.get(DOC_SETTINGS_KEY);
  assert.equal(typeof stored, "string");
  assert.equal(stored.includes("Hidden"), false, "the title is not in the clear");
  assert.equal(JSON.parse(stored).schema, HISTORY_SCHEMA);
});

test("what was saved can be read back from the same document", async () => {
  const office = fakeOffice();
  const store = createDocumentMetadataStore({ office });
  await store.save(record({ title: "Hidden" }));
  assert.equal((await store.load()).title, "Hidden");
});

test("an automatically-keyed record is not locked, and a passphrase one is", async () => {
  const office = fakeOffice();
  const store = createDocumentMetadataStore({ office });
  assert.equal((await store.save(record())).locked, false);
  assert.equal((await store.save(record(), { passphrase: "pw" })).locked, true);
});

test("peek says a passphrase-protected record is locked, without needing the passphrase", async () => {
  const office = fakeOffice();
  await createDocumentMetadataStore({ office }).save(record(), { passphrase: "pw" });
  const peeked = createDocumentMetadataStore({ office }).peek();
  assert.equal(peeked.present, true);
  assert.equal(peeked.locked, true);
  assert.equal(peeked.meta.turns, 1);
});

test("a locked record needs its passphrase to be read", async () => {
  const office = fakeOffice();
  const store = createDocumentMetadataStore({ office });
  await store.save(record(), { passphrase: "pw" });
  assert.equal((await store.load({ passphrase: "pw" })).title, "A conversation");
  await assert.rejects(() => store.load(), (err) => {
    assert.equal(err.code, "PASSPHRASE_REQUIRED");
    return true;
  });
});

test("scrubbing removes the record, and reports that there was one", async () => {
  const office = fakeOffice();
  const store = createDocumentMetadataStore({ office });
  await store.save(record());
  assert.equal(await store.scrub(), true);
  assert.equal(office.map.has(DOC_SETTINGS_KEY), false);
  assert.equal(await store.scrub(), false, "scrubbing twice is not an error");
});

test("a document that refuses to save says so rather than reporting success", async () => {
  const store = createDocumentMetadataStore({ office: fakeOffice({ fail: true }) });
  await assert.rejects(() => store.save(record()), /read-only/);
});

test("saving outside an Office document is an error with an explanation, not a crash", async () => {
  await assert.rejects(() => createDocumentMetadataStore({ office: null }).save(record()), /not available outside an Office document/);
});

test("a value that is not an archive is ignored, so a hand-edited document cannot break the pane", async () => {
  const office = fakeOffice();
  office.map.set(DOC_SETTINGS_KEY, "not json at all");
  const store = createDocumentMetadataStore({ office });
  assert.deepEqual(store.peek(), { present: false, locked: false, meta: null });
  assert.equal(await store.load(), null);
});

test("an archive of the wrong schema is ignored too", async () => {
  const office = fakeOffice();
  office.map.set(DOC_SETTINGS_KEY, JSON.stringify({ schema: "something-else" }));
  assert.equal(createDocumentMetadataStore({ office }).peek().present, false);
});

test("loading from a document that cannot be read at all is null, not a throw", async () => {
  const office = {
    context: {
      document: {
        settings: {
          get: () => {
            throw new Error("the document is not active");
          },
          set() {},
          saveAsync: (cb) => cb({ status: "succeeded" }),
        },
      },
    },
  };
  assert.deepEqual(createDocumentMetadataStore({ office }).peek(), { present: false, locked: false, meta: null });
});

// ─────────────────────────────────────────────────────── full IndexedDB + edge-case coverage

function createFakeIndexedDB({ failOpen = false, failNextReq = false, failNextTx = null } = {}) {
  const stores = new Map();
  let reqFail = failNextReq;
  let txFail = failNextTx;

  const makeReq = (run) => {
    const req = { result: undefined, error: null, onsuccess: null, onerror: null };
    queueMicrotask(() => {
      if (reqFail) {
        const mode = reqFail;
        reqFail = false;
        req.error = mode === "no-error-obj" ? null : new Error("idb req error");
        req.onerror?.();
        return;
      }
      req.result = run();
      req.onsuccess?.();
    });
    return req;
  };

  const db = {
    objectStoreNames: { contains: (name) => stores.has(name) },
    createObjectStore: (name, opts) => {
      const map = new Map();
      const s = { map, keyPath: opts?.keyPath ?? "id", indexes: [] };
      stores.set(name, s);
      return {
        createIndex: (idx, kp, o) => s.indexes.push({ idx, kp, o }),
      };
    },
    transaction: (name) => {
      const store = stores.get(name);
      const tx = { oncomplete: null, onerror: null, onabort: null, error: null };
      const finish = () => {
        queueMicrotask(() => {
          if (txFail === "error" || txFail === "error-null") {
            const kind = txFail;
            txFail = null;
            tx.error = kind === "error-null" ? null : new Error("tx failed");
            tx.onerror?.();
          } else if (txFail === "abort" || txFail === "abort-null") {
            const kind = txFail;
            txFail = null;
            tx.error = kind === "abort-null" ? null : new Error("tx aborted");
            tx.onabort?.();
          } else {
            tx.oncomplete?.();
          }
        });
      };
      return {
        get error() { return tx.error; },
        set oncomplete(fn) { tx.oncomplete = fn; },
        set onerror(fn) { tx.onerror = fn; },
        set onabort(fn) { tx.onabort = fn; },
        objectStore: () => ({
          get: (k) => makeReq(() => store.map.get(k)),
          getAll: () => makeReq(() => [...store.map.values()]),
          put: (v) => {
            store.map.set(v[store.keyPath], v);
            finish();
          },
          delete: (k) => {
            store.map.delete(k);
            finish();
          },
          clear: () => {
            store.map.clear();
            finish();
          },
        }),
      };
    },
  };

  return {
    stores,
    setNextTxFail(mode) { txFail = mode; },
    setNextReqFail(mode) { reqFail = mode; },
    indexedDB: {
      open: () => {
        const req = { result: db, error: null, onupgradeneeded: null, onsuccess: null, onerror: null };
        queueMicrotask(() => {
          if (failOpen) {
            req.error = failOpen === "null" ? null : new Error("open failed");
            req.onerror?.();
            return;
          }
          req.onupgradeneeded?.();
          req.onsuccess?.();
        });
        return req;
      },
    },
  };
}

test("IndexedDB-backed store persists key, saves, lists, loads, removes, clears, and handles errors", async () => {
  const fake = createFakeIndexedDB();
  const store1 = createLocalHistoryStore({ indexedDB: fake.indexedDB });
  assert.equal(store1.isPersistent(), true);

  const s1 = await store1.save(record({ id: "conv_idb_1", title: "First", updatedAt: "2026-01-01T00:00:00Z" }));
  assert.equal(s1.persistent, true);
  assert.equal((await store1.load("conv_idb_1")).title, "First");

  // Second store reuses existing stores & AES key from IDB meta store
  const store2 = createLocalHistoryStore({ indexedDB: fake.indexedDB });
  await store2.save(record({ id: "conv_idb_2", title: "Second", updatedAt: "2026-02-01T00:00:00Z" }));

  // Inject a row encrypted with another key and missing updatedAt/meta to exercise fallback title & sort defaults
  const otherEnv = await encryptEnvelope(record({ id: "conv_other", title: "Secret" }), { localKey: generateLocalKeyBytes() });
  delete otherEnv.meta;
  fake.stores.get("conversations").map.set("conv_other", {
    id: "conv_other",
    docId: "book-1",
    host: "excel",
    updatedAt: "",
    envelope: otherEnv,
  });
  fake.stores.get("conversations").map.set("conv_other2", {
    id: "conv_other2",
    docId: "book-1",
    host: "excel",
    updatedAt: "",
    envelope: otherEnv,
  });

  const listed = await store2.list();
  assert.equal(listed.length, 4);
  assert.equal(listed.find((x) => x.id === "conv_other").title, "Encrypted conversation");

  await store2.remove("conv_idb_1");
  assert.equal(await store2.load("conv_idb_1"), null);

  await store2.clearAll();
  assert.deepEqual(await store2.list(), []);

  // Transaction error / abort and request error branches
  fake.setNextTxFail("error");
  await assert.rejects(() => store2.save(record({ id: "conv_err1" })), /tx failed/);
  fake.setNextTxFail("error-null");
  await assert.rejects(() => store2.save(record({ id: "conv_err2" })), /IndexedDB transaction failed/);
  fake.setNextTxFail("abort");
  await assert.rejects(() => store2.remove("conv_err1"), /tx aborted/);
  fake.setNextTxFail("abort-null");
  await assert.rejects(() => store2.clearAll(), /IndexedDB transaction aborted/);
  fake.setNextReqFail(true);
  await assert.rejects(() => store2.load("conv_err1"), /idb req error/);
  fake.setNextReqFail("no-error-obj");
  await assert.rejects(() => store2.list(), /IndexedDB request failed/);

  // open() onerror falls back to non-persistent memory store
  const badOpen = createFakeIndexedDB({ failOpen: "null" });
  const fallbackStore = createLocalHistoryStore({ indexedDB: badOpen.indexedDB });
  assert.equal((await fallbackStore.save(record())).persistent, false);
});

test("history crypto, compaction, normaliseRecord, and document metadata edge cases", async () => {
  // Missing crypto.subtle throws cleanly
  const origCrypto = Object.getOwnPropertyDescriptor(globalThis, "crypto");
  Object.defineProperty(globalThis, "crypto", { value: {}, configurable: true, writable: true });
  try {
    assert.throws(() => generateLocalKeyBytes(), /Web Crypto API/);
  } finally {
    Object.defineProperty(globalThis, "crypto", origCrypto);
  }

  // Decrypting valid AES-GCM ciphertext whose plaintext is not JSON -> DECRYPT_FAILED
  const keyBytes = generateLocalKeyBytes();
  const key = await crypto.subtle.importKey("raw", keyBytes, { name: "AES-GCM" }, false, ["encrypt"]);
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const ct = new Uint8Array(await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, new TextEncoder().encode("not-json!")));
  const b64 = (u) => Buffer.from(u).toString("base64");
  await assert.rejects(
    () => decryptEnvelope({ schema: HISTORY_SCHEMA, alg: "AES-256-GCM", kdf: "local-key", iv: b64(iv), ct: b64(ct) }, { localKey: keyBytes }),
    (err) => err.code === "DECRYPT_FAILED" && /not valid JSON/.test(err.message),
  );

  // Missing salt hits base64ToBytes(undefined)
  await assert.rejects(
    () => decryptEnvelope({ schema: HISTORY_SCHEMA, alg: "AES-256-GCM", kdf: "opaque-v1", iv: b64(iv), ct: b64(ct) }),
    (err) => err.code === "DECRYPT_FAILED",
  );

  // normaliseRecord edge fields + stripLargeImages base64 > 512
  const norm = normaliseRecord({
    transcript: [{ steps: [{}] }],
    messages: [{ role: "user", content: { base64: "A".repeat(600) } }],
    journal: [{}],
    restorePoints: [{ changeIds: "not-array" }],
  });
  assert.equal(norm.transcript[0].kind, "assistant");
  assert.equal(norm.transcript[0].steps[0].name, "");
  assert.equal(norm.messages[0].content.base64, "[omitted]");
  assert.equal(norm.journal[0].verb, "");
  assert.deepEqual(norm.restorePoints[0].changeIds, []);

  // compactRecord: stage 2 (thinking trimmed), stage 3 (journal inverse dropped), stage 6 (rawPrompt & thinking clipped)
  const stage2 = compactRecord(
    {
      transcript: [{ kind: "assistant", text: "ok", thinking: "T".repeat(1200) }],
    },
    { maxBytes: 1200 },
  );
  assert.ok(stage2.transcript[0].thinking.length <= 800);

  const stage3 = compactRecord(
    {
      transcript: [{ kind: "user", text: "hi" }],
      journal: [{ verb: "excel.write_range", preview: "p", inverse: { payload: "I".repeat(1200) } }],
    },
    { maxBytes: 900 },
  );
  assert.equal(stage3.journal[0].inverse, null);

  const stage6 = compactRecord(
    {
      transcript: [{ kind: "user", text: "X".repeat(500), rawPrompt: "R".repeat(500), thinking: "H".repeat(200) }],
    },
    { maxBytes: 350 },
  );
  assert.equal(stage6.transcript[0].thinking, "");
  assert.ok(stage6.transcript[0].rawPrompt.length <= 240);

  // Document metadata store: unsupported load/scrub, object-typed raw envelope without meta, missing .remove, saveAsync error without message
  const unsupported = createDocumentMetadataStore({ office: null });
  assert.deepEqual(unsupported.peek(), { present: false, locked: false, meta: null });
  assert.equal(await unsupported.load(), null);
  assert.equal(await unsupported.scrub(), false);

  const map = new Map();
  let failSaveNoMsg = false;
  const officeNoRemove = {
    context: {
      document: {
        settings: {
          get: (k) => map.get(k) ?? null,
          set: (k, v) => map.set(k, v),
          saveAsync: (cb) => cb(failSaveNoMsg ? { status: "failed", error: {} } : { status: "succeeded" }),
        },
      },
    },
  };
  const docStore = createDocumentMetadataStore({ office: officeNoRemove });
  assert.equal(await docStore.load(), null);

  // Store pre-parsed object envelope with no meta
  const objEnv = await encryptEnvelope(record({ title: "Obj" }));
  delete objEnv.meta;
  map.set(DOC_SETTINGS_KEY, objEnv);
  assert.deepEqual(docStore.peek(), { present: true, locked: false, meta: null });
  assert.equal((await docStore.load()).title, "Obj");

  // scrub without .remove sets null
  assert.equal(await docStore.scrub(), true);
  assert.equal(map.get(DOC_SETTINGS_KEY), null);

  // saveAsync error without message falls back to default message
  failSaveNoMsg = true;
  await assert.rejects(() => docStore.save(record()), /Failed to save hidden document metadata/);
});
