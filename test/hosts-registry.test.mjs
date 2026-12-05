// Which host are we in, and which adapter do we build?
//
// One bundle serves Excel, Word and PowerPoint, so this module is the pane's single answer to
// "what am I?" — from what Office says, or from what is on the page when it says nothing. It
// also decides which verbs this build of Office can actually run, and loads the adapter for the
// host lazily so a Word pane never parses the Excel object model.

import assert from "node:assert/strict";
import test from "node:test";

import { HOSTS, createAdapterFor, detectHost, gateVerbs, hostLabel } from "../src/hosts/registry.js";

const clear = () => {
  delete globalThis.Excel;
  delete globalThis.Word;
  delete globalThis.PowerPoint;
};

test("the host is read from what Office says, whatever case it says it in", (t) => {
  t.after(clear);
  assert.equal(detectHost({ context: { host: "Excel" } }), "excel");
  assert.equal(detectHost({ context: { host: "WORD" } }), "word");
  assert.equal(detectHost({ context: { host: "PowerPoint" } }), "powerpoint");
  assert.equal(detectHost({ context: { host: "ExcelWeb" } }), "excel", "a web host name still names its app");
  // onReady's answer wins over the context, because it is the more specific statement.
  assert.equal(detectHost({ context: { host: "Excel" } }, { host: "Word" }), "word");
});

test("when Office names no host, the page's own APIs are the answer", (t) => {
  t.after(clear);
  assert.equal(detectHost(null), null);
  assert.equal(detectHost({}), null, "a context with nothing in it is no host");

  globalThis.Excel = { run: async () => {} };
  assert.equal(detectHost(null), "excel");
  clear();

  globalThis.Word = { run: async () => {} };
  assert.equal(detectHost(null), "word");
  clear();

  globalThis.PowerPoint = { run: async () => {} };
  assert.equal(detectHost(null), "powerpoint");
  clear();

  // Office is on the page, but none of the host APIs are: not a host this pane drives.
  globalThis.Excel = { run: "not a function" };
  assert.equal(detectHost({ context: {} }), null);
});

test("Outlook is a host, and a page with no mailbox API is not", (t) => {
  t.after(clear);
  assert.equal(detectHost({ context: { host: "Outlook" } }), "outlook", "a mailbox is a host this pane drives");
  assert.equal(detectHost({ context: {} }), null, "no host at all is no host");
  assert.equal(hostLabel("outlook"), "Outlook", "and it has a label like the others");
  assert.equal(hostLabel("thing"), "thing", "an unknown host is named as it came");
  assert.equal(hostLabel("excel"), "Excel");
  assert.equal(hostLabel(undefined), undefined);
});

test("a verb runs only when the Office build has its requirement set", () => {
  const verbs = {
    "excel.read_range": {},
    "excel.table_create": { host: "excel", requires: { set: "ExcelApi", version: "1.3" } },
    "excel.pivot_create": { host: "excel", requires: { set: "ExcelApi", version: "1.9" } },
    "word.write": { host: "word", requires: { set: "WordApi", version: "1.3" } },
  };

  const all = gateVerbs(verbs);
  assert.deepEqual(all.supported, Object.keys(verbs), "with nothing to ask, every verb is offered");
  assert.deepEqual(all.unsupportedReasons, {});

  const old = gateVerbs(verbs, { isSetSupported: (set, version) => (set === "ExcelApi" ? Number(version) < 1.5 : true) });
  assert.deepEqual(old.supported, ["excel.read_range", "excel.table_create", "word.write"], "a set this build does have stays");
  assert.deepEqual(old.unsupportedReasons, {
    "excel.pivot_create": "ExcelApi 1.9 is not available in this version of Excel",
  });
  // A host this table does not know is named by its key rather than as undefined.
  const unknownHost = gateVerbs({ "thing.do": { host: "thing", requires: { set: "ThingApi", version: "1.1" } } }, { isSetSupported: () => false });
  assert.deepEqual(unknownHost.unsupportedReasons, { "thing.do": "ThingApi 1.1 is not available in this version of thing" });
  assert.deepEqual(gateVerbs({}), { supported: [], unsupportedReasons: {} });
});

test("an adapter is imported only when it is asked for, and not at all without its host", async (t) => {
  t.after(clear);
  // Each adapter is a dynamic import: a Word pane must not parse the Excel object model.
  // Without the host API on the page there is nothing to build against, and the adapter says so
  // rather than half-working.
  clear();
  await assert.rejects(() => createAdapterFor("excel"), /Office\.js is not loaded/);
  await assert.rejects(() => createAdapterFor("word"), /Office\.js is not loaded|Word/);
  await assert.rejects(() => createAdapterFor("outlook"), /Mailbox API is not loaded/);
  await assert.rejects(() => createAdapterFor(undefined), /no adapter for host undefined/);

  // With each host API present, its adapter is built — and only then.
  const hostRun = async (fn) => fn({ workbook: {}, document: {}, presentation: {}, sync: async () => {} });
  for (const [api, host, entry] of [
    ["Excel", "excel", "execute"],
    ["Word", "word", "execute"],
    ["PowerPoint", "powerpoint", "execute"],
  ]) {
    globalThis[api] = { run: hostRun, RichAPI: { Error: class extends Error {} } };
    const adapter = await createAdapterFor(host);
    assert.equal(typeof adapter, "object", `${host} built an adapter`);
    assert.equal(typeof adapter[entry], "function", `${host} adapter runs a verb`);
    clear();
  }
});

test("every host in the table points at an adapter that exists", async () => {
  for (const [key, host] of Object.entries(HOSTS)) {
    assert.equal(host.kind, key);
    assert.equal(host.officeHost.toLowerCase(), key === "powerpoint" ? "powerpoint" : key);
    await import(new URL(`../src/hosts/${key}/index.js`, import.meta.url));
    assert.match(host.adapter, new RegExp(`^../hosts/${key}/index\\.js$`));
  }
});
