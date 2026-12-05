// The guard, seen from the outside: one URL as the guard judges it, and what the pane can
// ask it afterwards.
//
// test/guard.test.mjs already drives every patched entry point (fetch, XHR, WebSocket,
// EventSource, sendBeacon). This file is the other half — the surface the pane and the
// Network panel use: `allows`, `classify`, `setOrigin`, `refuse` and `report`, plus the
// address arithmetic underneath them and the one rule a policy cannot express: a redirect
// from the configured origin is refused rather than followed.

import assert from "node:assert/strict";
import test from "node:test";
import { BLOCKED, addressOf, createNetworkGuard } from "../src/core/guard.js";

const ALLOWED = "https://llm.example";
const PAGE = "https://pages.example/llm-office/index.html";

/** A window with the parts the guard patches, and a fetch that says what it was given. */
function fakeWindow({ href = PAGE, redirected = false, target = null } = {}) {
  const reached = [];
  const win = {
    location: { href },
    fetch: async (input) => {
      reached.push(String(input));
      return { ok: true, status: 200, redirected, url: target ?? String(input) };
    },
    navigator: { sendBeacon: () => true },
    XMLHttpRequest: class {
      open() {}
      send() {}
    },
    WebSocket: class {},
    EventSource: class {},
  };
  win.reached = reached;
  return win;
}

// ─────────────────────────────────────────────────────── one URL, as judged

test("an address is its origin and path, with no query and no fragment", () => {
  assert.deepEqual(addressOf("https://host:8443/a/b?q=1#top"), {
    origin: "https://host:8443",
    address: "https://host:8443/a/b",
    full: "https://host:8443/a/b?q=1#top",
  });
});

test("a relative address is judged against the page it came from, exactly as a browser would", () => {
  assert.equal(addressOf("/v1/models", "https://pages.example/x/").origin, "https://pages.example");
});

test("something that is not a URL is passed through rather than invented", () => {
  assert.deepEqual(addressOf("not a url", "not a base either"), { origin: "", address: "not a url", full: "not a url" });
});

test("an absent address resolves to the inert bundle origin, as a browser would resolve an empty href", () => {
  assert.equal(addressOf(null).origin, "https://bundle.invalid");
  assert.equal(addressOf("").address, "https://bundle.invalid/");
});

// ─────────────────────────────────────────────────────── what is allowed

test("the configured origin is allowed, whatever its path", () => {
  const guard = createNetworkGuard({ origin: ALLOWED });
  assert.equal(guard.allows(`${ALLOWED}/v1/models`), true);
  assert.equal(guard.allows(`${ALLOWED}/v1/chat/completions?x=1`), true);
});

test("another origin is not, however similar its name", () => {
  const guard = createNetworkGuard({ origin: ALLOWED });
  assert.equal(guard.allows("https://llm.example.evil/v1"), false);
  assert.equal(guard.allows("http://llm.example/v1"), false);
});

test("a different port is a different origin", () => {
  const guard = createNetworkGuard({ origin: "https://llm.example:8443" });
  assert.equal(guard.allows("https://llm.example/v1"), false);
  assert.equal(guard.allows("https://llm.example:8443/v1"), true);
});

test("with no origin configured nothing is allowed at all", () => {
  const guard = createNetworkGuard({});
  assert.equal(guard.origin, "");
  assert.equal(guard.allows("https://anything/"), false);
});

test("classify answers with the address it judged, so a refusal can name it", () => {
  const guard = createNetworkGuard({ origin: ALLOWED });
  assert.deepEqual(guard.classify("https://other.example/x?y=1"), {
    ok: false,
    origin: "https://other.example",
    address: "https://other.example/x",
  });
});

// ─────────────────────────────────────────────────────── pointing it somewhere else

test("a new base URL is picked up without re-patching the window", () => {
  const win = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win });
  guard.setOrigin("https://other.example");
  assert.equal(guard.origin, "https://other.example");
  assert.equal(guard.allows("https://other.example/v1"), true);
  assert.equal(guard.allows(`${ALLOWED}/v1`), false);
});

test("an empty origin puts the guard back to refusing everything", () => {
  const guard = createNetworkGuard({ origin: ALLOWED });
  guard.setOrigin("");
  assert.equal(guard.allows(`${ALLOWED}/v1`), false);
});

test("a second guard on the same window reuses the patched functions", () => {
  const win = fakeWindow();
  const first = createNetworkGuard({ origin: ALLOWED, window: win });
  const second = createNetworkGuard({ origin: "https://other.example", window: win });
  assert.equal(second.patched(), true);
  assert.equal(second.origin, "https://other.example", "the newest origin wins");
  // The window's fetch is still the guarded one, not a wrapper around a wrapper.
  assert.equal(typeof win.fetch, "function");
  assert.equal(win.fetch.toString().includes("guardFetch"), true);
  assert.equal(first.patched(), true);
});

test("without a window nothing is patched: Node and the tests get the function alone", () => {
  assert.equal(createNetworkGuard({ origin: ALLOWED }).patched(), false);
});

// ─────────────────────────────────────────────────────── the network panel's memory

test("a report starts empty, with the allowed origin named", () => {
  const report = createNetworkGuard({ origin: ALLOWED, window: fakeWindow() }).report();
  assert.deepEqual(report.allowed, [ALLOWED]);
  assert.deepEqual(report.contacts, []);
  assert.equal(report.refused, 0);
});

test("a guarded request is counted against its origin", async () => {
  const guard = createNetworkGuard({ origin: ALLOWED, window: fakeWindow() });
  await guard.fetch(`${ALLOWED}/v1/models`);
  await guard.fetch(`${ALLOWED}/v1/chat/completions`);
  const report = guard.report();
  assert.equal(report.contacts.length, 1);
  assert.equal(report.contacts[0].url, ALLOWED);
  assert.equal(report.contacts[0].count, 2);
});

test("a refusal is recorded with its kind and the address that was aimed at", async () => {
  const guard = createNetworkGuard({ origin: ALLOWED, window: fakeWindow() });
  await assert.rejects(() => guard.fetch("https://evil.example/collect"), new RegExp(BLOCKED));
  const report = guard.report();
  assert.equal(report.refused, 1);
  assert.equal(report.refusals[0].kind, "fetch");
  assert.equal(report.refusals[0].address, "https://evil.example/collect");
});

test("a refusal the pane causes itself is recorded too, with the reason it was refused", () => {
  const guard = createNetworkGuard({ origin: ALLOWED });
  const entry = guard.refuse("websocket", "wss://evil.example/socket");
  assert.equal(entry.kind, "websocket");
  assert.match(entry.why, /WebSocket|socket/i);
  assert.equal(guard.report().refused, 1);
});

test("the report keeps the last twenty refusals but counts every one", () => {
  const guard = createNetworkGuard({ origin: ALLOWED });
  for (let i = 0; i < 30; i += 1) guard.refuse("xhr", `https://evil.example/${i}`);
  const report = guard.report();
  assert.equal(report.refused, 30);
  assert.equal(report.refusals.length, 20);
  assert.match(report.refusals.at(-1).address, /29$/);
});

test("the report says which origin served the page, and whether that is the model server", () => {
  const report = createNetworkGuard({ origin: ALLOWED, window: fakeWindow() }).report();
  assert.equal(report.home.origin, "https://pages.example");
  assert.equal(report.home.isLlmOrigin, false);
});

test("a self-hosted box that serves both the page and the model is recognised as one origin", () => {
  const win = fakeWindow({ href: `${ALLOWED}/llm-office/index.html` });
  const report = createNetworkGuard({ origin: ALLOWED, window: win }).report();
  assert.equal(report.home.isLlmOrigin, true);
});

test("a request aimed at the origin that served the page is counted separately, because it is the interesting one", async () => {
  const guard = createNetworkGuard({ origin: ALLOWED, window: fakeWindow() });
  await assert.rejects(() => guard.fetch("https://pages.example/llm-office/tracker.js"));
  assert.equal(guard.report().home.refused, 1);
});

// ─────────────────────────────────────────────────────── the redirect rule

test("a redirect from the configured origin is refused, because nothing approved the second address", async () => {
  const win = fakeWindow({ redirected: true, target: "https://elsewhere.example/x" });
  const guard = createNetworkGuard({ origin: ALLOWED, window: win });
  await assert.rejects(() => guard.fetch(`${ALLOWED}/v1/models`), (err) => {
    assert.match(err.message, new RegExp(`^${BLOCKED}`));
    assert.match(err.message, /elsewhere\.example/);
    return true;
  });
  assert.equal(guard.report().refusals[0].kind, "redirect");
});

test("the guarded fetch asks the browser not to follow a redirect in the first place", async () => {
  const seen = [];
  const win = {
    location: { href: PAGE },
    fetch: async (input, init = {}) => {
      seen.push(init);
      return { ok: true, status: 200, redirected: false, url: String(input) };
    },
  };
  const guard = createNetworkGuard({ origin: ALLOWED, window: win });
  await guard.fetch(`${ALLOWED}/v1/models`, { method: "GET" });
  assert.equal(seen[0].redirect, "error");
  assert.equal(seen[0].method, "GET", "the caller's own options survive");
});
