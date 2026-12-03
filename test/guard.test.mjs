// C3: a request to anything but the configured LLM origin is refused, before it exists.
//
// The fake window below has the same escape hatches a browser has — fetch, XHR,
// WebSocket, EventSource, sendBeacon — and each one is checked: the patched version
// records the refusal and throws (or returns false for a beacon), and the underlying
// function is never reached.

import assert from "node:assert/strict";
import test from "node:test";
import { BLOCKED, createNetworkGuard } from "../src/core/guard.js";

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
});
