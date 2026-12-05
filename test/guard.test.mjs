// C3: a request to anything but the configured LLM origin is refused, before it exists.
//
// The fake window below has the same escape hatches a browser has — fetch, XHR,
// WebSocket, EventSource, sendBeacon — and each one is checked: the patched version
// records the refusal and throws (or returns false for a beacon), and the underlying
// function is never reached.

import assert from "node:assert/strict";
import test from "node:test";
import { BLOCKED, addressOf, createNetworkGuard } from "../src/core/guard.js";

const ALLOWED = "http://127.0.0.1:11434";
const OTHER = "https://elsewhere.example";

/** A window with the parts the guard patches, and a log of what actually got through. */
function fakeWindow(sendBeacon = () => true) {
  const reached = [];
  const win = {
    location: { href: "https://pages.example/llm-office/index.html" },
    fetch: async (input) => {
      reached.push(String(input));
      return { ok: true, status: 200, redirected: false, url: String(input), headers: new Headers(), text: async () => "{}", json: async () => ({}) };
    },
    navigator: { sendBeacon },
    XMLHttpRequest: class {
      open(method, url) {
        reached.push(`xhr:${url}`);
      }
      send() {
        reached.push("xhr:send");
      }
    },
    WebSocket: class WebSocket {
      constructor(url) {
        reached.push(`ws:${url}`);
      }
    },
    EventSource: class EventSource {
      constructor(url) {
        reached.push(`es:${url}`);
      }
    },
    RTCPeerConnection: class RTCPeerConnection {
      constructor() {
        reached.push("rtc");
      }
    },
  };
  return { win, reached };
}

test("the window's own fetch is called with the window as its receiver", async () => {
  // A browser's native fetch throws "Illegal invocation" when it is called without the
  // window as `this`, and Node's fetch never does. The fake below is that strict, so the
  // guard has to bind the original once, in patch(), as it does in a real page.
  const strict = {
    location: { href: "https://pages.example/llm-office/index.html" },
    fetch: function fetch(input) {
      if (this !== strict) throw new TypeError("Failed to execute fetch on Window: Illegal invocation");
      return Promise.resolve({ ok: true, status: 200, redirected: false, url: String(input), headers: new Headers() });
    },
  };
  const guard = createNetworkGuard({ origin: ALLOWED, window: strict, install: true });
  const res = await strict.fetch(`${ALLOWED}/v1/models`);
  assert.equal(res.status, 200);
  assert.equal(guard.report().contacts[0].count, 1);
});

test("the configured origin is allowed, and the request is made", async () => {
  const { win, reached } = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  const res = await win.fetch(`${ALLOWED}/v1/models`);
  assert.equal(res.status, 200);
  assert.deepEqual(reached, [`${ALLOWED}/v1/models`]);
  const report = guard.report();
  assert.deepEqual(report.allowed, [ALLOWED]);
  assert.equal(report.contacts[0].url, ALLOWED);
  assert.equal(report.contacts[0].count, 1);
  assert.equal(report.refused, 0);
});

test("a request to any other origin is refused and never reaches the network", async () => {
  const { win, reached } = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  await assert.rejects(() => win.fetch(`${OTHER}/v1/chat/completions`), new RegExp(BLOCKED));
  assert.deepEqual(reached, [], "the underlying fetch must not be called");
  const report = guard.report();
  assert.equal(report.refused, 1);
  assert.equal(report.refusals[0].kind, "fetch");
  assert.equal(report.refusals[0].address, `${OTHER}/v1/chat/completions`);
});

test("the origin has to match exactly: another port, another scheme, another host", async () => {
  const { win } = fakeWindow();
  const guard = createNetworkGuard({ origin: "https://llm.example:8443", window: win, fetchImpl: win.fetch, install: true });
  for (const url of ["https://llm.example/v1/models", "http://llm.example:8443/v1/models", "https://llm.example:8444/v1/models", "https://llm.example.evil/v1/models"]) {
    await assert.rejects(() => win.fetch(url), new RegExp(BLOCKED), url);
  }
  assert.equal(guard.report().refused, 4);
});

test("with no base URL configured, nothing at all is reachable", async () => {
  const { win, reached } = fakeWindow();
  const guard = createNetworkGuard({ origin: "", window: win, fetchImpl: win.fetch, install: true });
  await assert.rejects(() => win.fetch("https://anywhere.example/v1/models"), new RegExp(BLOCKED));
  assert.deepEqual(reached, []);
  assert.deepEqual(guard.report().allowed, []);
});

test("XMLHttpRequest is refused on open, and stays refused if it is sent anyway", () => {
  const { win, reached } = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });

  const allowed = new win.XMLHttpRequest();
  allowed.open("GET", `${ALLOWED}/v1/models`);
  allowed.send();
  assert.deepEqual(reached, [`xhr:${ALLOWED}/v1/models`, "xhr:send"]);

  const refused = new win.XMLHttpRequest();
  assert.throws(() => refused.open("GET", `${OTHER}/v1/models`), new RegExp(BLOCKED));
  assert.throws(() => refused.send(), new RegExp(BLOCKED));
  const kinds = guard.report().refusals.map((entry) => entry.kind);
  assert.deepEqual(kinds, ["xhr"]);
});

test("WebSocket, EventSource and WebRTC are refused outright", () => {
  const { win, reached } = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  assert.throws(() => new win.WebSocket(`wss://${new URL(ALLOWED).host}/ws`), new RegExp(BLOCKED));
  assert.throws(() => new win.EventSource(`${ALLOWED}/events`), new RegExp(BLOCKED));
  assert.throws(() => new win.RTCPeerConnection(), new RegExp(BLOCKED));
  assert.deepEqual(reached, []);
  assert.deepEqual(
    guard.report().refusals.map((entry) => entry.kind),
    ["websocket", "eventsource", "rtc"],
  );
});

test("sendBeacon says it could not queue anything, and records the attempt", () => {
  let beaconCalls = 0;
  const { win } = fakeWindow(() => {
    beaconCalls += 1;
    return true;
  });
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  assert.equal(win.navigator.sendBeacon(`${ALLOWED}/collect`, "x"), false);
  assert.equal(beaconCalls, 0, "the real sendBeacon must not be called");
  assert.equal(guard.report().refusals[0].kind, "beacon");
});

test("a redirect from the configured origin is refused rather than followed", async () => {
  const { win } = fakeWindow();
  win.fetch = async (input) => ({ ok: true, status: 200, redirected: true, url: "https://elsewhere.example/landing" });
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  await assert.rejects(() => win.fetch(`${ALLOWED}/v1/models`), new RegExp(BLOCKED));
  assert.equal(guard.report().refusals[0].kind, "redirect");
});

test("the guard's fetch carries redirect: error, so the browser cannot follow one either", async () => {
  const seen = [];
  const guard = createNetworkGuard({
    origin: ALLOWED,
    fetchImpl: async (input, init) => {
      seen.push(init);
      return { ok: true, status: 200, redirected: false, url: String(input), headers: new Headers() };
    },
  });
  await guard.fetch(`${ALLOWED}/v1/models`, { method: "GET" });
  assert.equal(seen[0].redirect, "error");
});

test("editing the base URL re-points the same patches, and the old origin stops working", async () => {
  const { win, reached } = fakeWindow();
  const first = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  const second = createNetworkGuard({ origin: OTHER, window: win, fetchImpl: win.fetch, install: true });
  assert.equal(first.patched(), true);
  await win.fetch(`${OTHER}/v1/models`);
  assert.deepEqual(reached, [`${OTHER}/v1/models`]);
  await assert.rejects(() => win.fetch(`${ALLOWED}/v1/models`), new RegExp(BLOCKED));
  assert.deepEqual(second.report().allowed, [OTHER]);
});

test("a relative URL is resolved against the page before it is judged", async () => {
  const { win } = fakeWindow();
  const guard = createNetworkGuard({ origin: "https://llm.example", window: win, fetchImpl: win.fetch, install: true });
  await assert.rejects(() => win.fetch("/api/chat"), new RegExp(BLOCKED));
  assert.equal(guard.report().refusals[0].address, "https://pages.example/api/chat");
  // The same question asked through the guard's own classify/allows, which read the page's
  // address from the window it was given.
  assert.equal(guard.classify("/api/chat").address, "https://pages.example/api/chat");
  assert.equal(guard.allows("https://llm.example/v1/models"), true);
});

// ───────────────────────── the page's own origin, an address that will not parse, an odd patch

test("an address that cannot even be parsed is still refused, and recorded as it arrived", async () => {
  assert.deepEqual(addressOf("http://["), { origin: "", address: "http://[", full: "http://[" });
  // Nothing at all resolves against the bundle origin, which is what an empty relative URL is.
  assert.deepEqual(addressOf(undefined), { origin: "https://bundle.invalid", address: "https://bundle.invalid/", full: "https://bundle.invalid/" });
  const { win } = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  await assert.rejects(() => win.fetch("http://["), new RegExp(BLOCKED));
  assert.equal(guard.report().refusals[0].address, "http://[");
});

test("a request aimed at the place the page was downloaded from is counted apart", async () => {
  const { win } = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  // The page's own origin, which is not the model server: a beacon to it is the thing the
  // audit exists to catch, so it is counted twice — refused, and refused *at home*.
  await assert.rejects(() => win.fetch("https://pages.example/collect"), new RegExp(BLOCKED));
  const home = guard.report().home;
  assert.equal(home.origin, "https://pages.example");
  assert.equal(home.isLlmOrigin, false);
  assert.equal(home.refused, 1);
  assert.equal(home.contacted, 0, "nothing was allowed to reach it");
});

test("when the model server is the page's own origin, the requests to it are the chat", async () => {
  const { win } = fakeWindow();
  win.location.href = `${ALLOWED}/llm-office/index.html`;
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  await win.fetch(`${ALLOWED}/v1/models`);
  await win.fetch(`${ALLOWED}/v1/models`);
  const home = guard.report().home;
  assert.equal(home.isLlmOrigin, true);
  assert.equal(home.contacted, 2);
  assert.equal(home.refused, 0);
});

test("a refusal of an unknown kind is still given a reason: the one every request has", () => {
  const { win } = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  const entry = guard.refuse("something-new", `${ALLOWED}/v1/models`);
  assert.equal(entry.why, "the only address this pane may contact is the LLM origin you configured");
  assert.equal(guard.report().refused, 1);
});

test("the guard counts every refusal and keeps the last twenty to show", () => {
  const { win } = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  for (let index = 0; index < 60; index += 1) guard.refuse("fetch", `${OTHER}/${index}`);
  const report = guard.report();
  assert.equal(report.refused, 60, "the count is what happened, however many are kept to show");
  assert.equal(report.refusals.length, 20, "and the panel shows the last twenty");
  assert.match(report.refusals.at(-1).address, /\/59$/);
});

test("a window that will not take a hidden property still gets a guard", async () => {
  const { win } = fakeWindow();
  // A page object with the guard cell already defined and not configurable: defineProperty
  // throws, and the guard falls back to assigning it.
  Object.defineProperty(win, "__llmOfficeGuard", { value: undefined, configurable: false, writable: true });
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  await win.fetch(`${ALLOWED}/v1/models`);
  assert.equal(guard.report().contacts[0].count, 1);
  assert.equal(typeof win.__llmOfficeGuard, "object", "the cell lives on the window either way");
});

test("the guard can be re-pointed at a new origin without patching anything twice", async () => {
  const { win, reached } = fakeWindow();
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  assert.equal(guard.origin, ALLOWED, "the getter is what the pane reads to say where it may go");
  assert.equal(guard.setOrigin(OTHER), OTHER);
  await win.fetch(`${OTHER}/v1/models`);
  assert.deepEqual(reached, [`${OTHER}/v1/models`]);
  // An empty origin means nothing is reachable, which is the state before Settings is filled in.
  assert.equal(guard.setOrigin(""), "");
  await assert.rejects(() => win.fetch(`${OTHER}/v1/models`), new RegExp(BLOCKED));
  assert.equal(guard.patched(), true, "the window was patched once and stays patched");
});

test("a navigator that will not be patched, on itself or on its prototype, is left to the policy", () => {
  // An engine that freezes both: the guard cannot install its beacon refusal, and says nothing
  // rather than failing to start. What stops the beacon then is the page's connect-src.
  const prototype = Object.freeze({
    sendBeacon() {
      return true;
    },
  });
  const navigator = Object.create(prototype);
  Object.defineProperty(navigator, "sendBeacon", { configurable: false, writable: false, value: () => true });
  const win = {
    location: { href: "https://pages.example/llm-office/index.html" },
    fetch: async (input) => ({ ok: true, status: 200, redirected: false, url: String(input), headers: new Headers() }),
    navigator,
  };
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  assert.equal(guard.patched(), true, "the rest of the guard is installed anyway");
  assert.equal(navigator.sendBeacon("https://elsewhere.example/collect", "x"), true, "the original is still the original");
  assert.equal(guard.report().refused, 0, "and nothing was recorded, because nothing was refused");
});

test("a guard with no window judges against nothing, which is how a Node caller uses it", async () => {
  const seen = [];
  const guard = createNetworkGuard({
    origin: ALLOWED,
    fetchImpl: async (input, init) => {
      seen.push({ input, init });
      return { ok: true, status: 200, redirected: false, url: String(input), headers: new Headers() };
    },
  });
  assert.equal(guard.patched(), false, "there is nothing to patch");
  assert.equal(guard.allows(`${ALLOWED}/v1/models`), true);
  // A relative URL with no page to resolve it against falls back to the inert bundle origin,
  // which is never the configured one: so it is refused.
  assert.equal(guard.classify("/v1/models").origin, "https://bundle.invalid");
  assert.equal(guard.allows("/v1/models"), false);
  // A URL object and a Request-shaped object are both read for their address.
  const url = new URL(`${ALLOWED}/v1/models`);
  assert.equal(guard.allows(url), true);
  // A Request-shaped object is read for its address by the guard's own fetch, which is where a
  // caller can hand one over.
  await guard.fetch({ url: `${ALLOWED}/v1/models` });
  assert.deepEqual(seen[0].input, { url: `${ALLOWED}/v1/models` });
  assert.deepEqual(seen[0].init, { redirect: "error" });

  // A window object with no location either: the same answer, and the same default base.
  const bare = { fetch: async () => ({ ok: true, status: 200, redirected: false, url: ALLOWED, headers: new Headers() }) };
  const bareGuard = createNetworkGuard({ origin: ALLOWED, window: bare, fetchImpl: bare.fetch, install: true });
  assert.equal(bareGuard.allows(`${ALLOWED}/v1/models`), true);
});

test("a refusal is named by its address, or says there was none", async () => {
  // A page whose own address cannot be parsed is the one case with nothing to resolve
  // against: the refusal is still recorded, and the failure still names what happened.
  const win = { location: { href: "not a url" }, fetch: async () => ({ ok: true }) };
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  // A relative URL is recorded as it arrived; a request with no address at all has none.
  await assert.rejects(() => win.fetch("/v1/models"), /refused by the llm-office network guard: \/v1\/models/);
  await assert.rejects(() => win.fetch(undefined), /refused by the llm-office network guard: \(no address\)/);
  assert.equal(guard.report().refusals[1].address, "");

  const quiet = createNetworkGuard({ origin: ALLOWED, fetchImpl: async () => ({ ok: true }) });
  assert.equal(quiet.refuse("fetch", "").address, "https://bundle.invalid/", "with nothing else to go on, the address is the inert origin");
});

test("a redirect with no address of its own is reported against the address that was asked for", async () => {
  const guard = createNetworkGuard({
    origin: ALLOWED,
    fetchImpl: async () => ({ ok: true, status: 200, redirected: true, url: "", headers: new Headers() }),
  });
  await assert.rejects(() => guard.fetch(`${ALLOWED}/v1/models`), new RegExp(`${ALLOWED}/v1/models`));
  assert.equal(guard.report().refusals[0].kind, "redirect");
});

test("a window with no fetch of its own is patched to the one it was given", async () => {
  const reached = [];
  const injected = async (input) => {
    reached.push(String(input));
    return { ok: true, status: 200, redirected: false, url: String(input), headers: new Headers() };
  };
  const win = { location: { href: "https://pages.example/llm-office/index.html" } };
  const guard = createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: injected, install: true });
  // A window with no fetch is not given one — but the guard's own fetch uses the injected one.
  assert.equal(win.fetch, undefined);
  await guard.fetch(`${ALLOWED}/v1/models`);
  assert.deepEqual(reached, [`${ALLOWED}/v1/models`], "the injected fetch is what a window without one gets");
});

test("a refused socket keeps the constants the original class published", () => {
  class WithConstants {
    static CONNECTING = 0;
    static OPEN = 1;
    static CLOSING = 2;
    static CLOSED = 3;
  }
  const win = { location: { href: "https://pages.example/" }, WebSocket: WithConstants, fetch: async () => ({ ok: true }) };
  createNetworkGuard({ origin: ALLOWED, window: win, fetchImpl: win.fetch, install: true });
  assert.equal(win.WebSocket.CONNECTING, 0);
  assert.equal(win.WebSocket.CLOSED, 3);
  assert.throws(() => new win.WebSocket("wss://llm.example/ws"), new RegExp(BLOCKED));
});
