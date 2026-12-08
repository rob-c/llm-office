// The runtime guard: after the page has loaded, one origin is reachable and no other.
//
// A Content-Security-Policy does most of this job, and the page carries one (core/csp.js).
// Two things a policy cannot do are done here instead: it cannot name an origin that is
// only chosen later, in the settings screen, and it cannot explain a refusal. So every
// request the pane makes is classified first, refused with a reason if it is not the
// configured LLM origin, and counted if it is. The pane's Network panel is reading this
// file's memory.
//
// What is patched, and only when a browser is present:
//
//   fetch · XMLHttpRequest · WebSocket · EventSource · navigator.sendBeacon · RTCPeerConnection
//
// Redirects are refused as well (`redirect: "error"`): a server that answers the chat
// request with a 302 could otherwise send the conversation to an address of its choosing,
// and the guard would have approved only the first hop.
//
// The refusal list is this session's memory. Nothing here writes to storage, a file, a
// URL or the console: a record of where somebody's questions went is a thing to leak.

/** The one shape of failure the guard produces, so a caller can recognise it. */
export const BLOCKED = "refused by the llm-office network guard";

const REASONS = {
  fetch: "the only address this pane may contact is the LLM origin you configured",
  xhr: "the only address this pane may contact is the LLM origin you configured",
  websocket: "no socket is opened: answers arrive as an HTTP response body",
  eventsource: "no EventSource is used: the stream is read from a fetch response",
  beacon: "sendBeacon posts in the background, and this pane never posts in the background",
  rtc: "no peer connection is made",
  redirect: "the configured origin answered with a redirect, and a redirect is not followed",
  frame: "nothing here is shown in a frame",
};

/** One URL as the guard sees it: scheme, host, port and path; no query, no fragment. */
export function addressOf(raw, base = "https://bundle.invalid/") {
  try {
    const url = new URL(String(raw ?? ""), base);
    const origin = url.origin === "null" ? "" : url.origin;
    const address = origin ? `${origin}${url.pathname}` : `${url.protocol}${url.pathname}`;
    return { origin, address, full: url.href };
  } catch {
    return { origin: "", address: String(raw ?? ""), full: String(raw ?? "") };
  }
}

function freshCell() {
  return { origin: "", home: "", homeRefused: 0, refusedTotal: 0, contacts: new Map(), refusals: [], installed: false, originals: {} };
}

/**
 * One cell per window. A second guard (after the base URL is edited) reuses the patched
 * functions and only changes the origin they consult, so patches are never stacked and
 * the original fetch is the original fetch.
 */
function cellFor(target) {
  if (!target) return freshCell();
  if (!target.__llmOfficeGuard) {
    try {
      Object.defineProperty(target, "__llmOfficeGuard", { value: freshCell(), configurable: true, writable: true });
    } catch {
      target.__llmOfficeGuard = freshCell();
    }
  }
  return target.__llmOfficeGuard;
}

const nowMs = () => Date.now();

function classifyIn(cell, raw, base) {
  const { origin, address } = addressOf(raw, base);
  if (!cell.origin || !origin || origin !== cell.origin) return { ok: false, origin, address };
  return { ok: true, origin, address };
}

function refuseIn(cell, kind, url, why = REASONS[kind] ?? REASONS.fetch) {
  const { origin, address } = addressOf(url, cell.base || undefined);
  // Counted apart, and never dropped from the count: a request aimed at the place this page
  // was downloaded from is the one a reader most wants to know was refused.
  if (cell.home && origin === cell.home && cell.home !== cell.origin) cell.homeRefused += 1;
  // Never store query strings or fragments in the refusal log (they can carry tokens/keys).
  const entry = { at: nowMs(), kind, url: address, address, why };
  cell.refusedTotal += 1;
  cell.refusals.push(entry);
  if (cell.refusals.length > 50) cell.refusals.shift();
  return entry;
}

function contactIn(cell, origin) {
  const seen = cell.contacts.get(origin) ?? { count: 0, first: nowMs(), last: 0 };
  seen.count += 1;
  seen.last = nowMs();
  cell.contacts.set(origin, seen);
}

function blocked(address) {
  return new TypeError(`${BLOCKED}: ${address || "(no address)"}`);
}

/**
 * @param {object} [o]
 * @param {string} [o.origin]      the configured LLM origin; nothing at all when empty
 * @param {object} [o.window]      the global to patch; injected by tests
 * @param {Function} [o.fetchImpl] the real fetch, which the guarded one wraps
 * @param {boolean} [o.install]    patch the window (true in a browser, false in Node)
 */
export function createNetworkGuard({ origin = "", window: win = null, fetchImpl = globalThis.fetch, install = Boolean(win) } = {}) {
  const cell = cellFor(install ? win : null);
  const allowed = origin ? addressOf(origin).origin : "";
  cell.origin = allowed;
  // A relative URL is judged against the page it came from, exactly as a browser would.
  cell.base = win?.location?.href ?? "";
  // The origin this page was downloaded from — GitHub Pages, or wherever it is self-hosted.
  const here = addressOf(cell.base || "about:blank").origin;
  cell.home = /^https?:/.test(here) ? here : "";
  // With a window, the original fetch is the window's own, captured by patch() below.
  // Without one (Node, a test) it is whatever was injected.
  if (!install) cell.originals.fetch ??= fetchImpl;

  /** A fetch that refuses anything but the configured origin. */
  const guardFetch = async (input, init = {}) => {
    const raw = typeof input === "string" || input instanceof URL ? String(input) : input?.url;
    const verdict = classifyIn(cell, raw, win?.location?.href);
    if (!verdict.ok) {
      refuseIn(cell, "fetch", raw);
      throw blocked(verdict.address);
    }
    contactIn(cell, verdict.origin);
    // `redirect: "error"` is the part a policy cannot do: a 302 from the configured
    // origin would otherwise carry the request somewhere this guard never approved.
    const res = await cell.originals.fetch(input, { ...init, redirect: "error" });
    if (res?.redirected) {
      refuseIn(cell, "redirect", res.url || verdict.address);
      throw blocked(res.url || verdict.address);
    }
    return res;
  };

  /** Patch by naming, once per window. Every wrapper consults the cell, not a closure. */
  function patch(target) {
    if (!target || cell.installed) return;
    // A native fetch must be called with the window as its receiver: a bare call throws
    // "Illegal invocation" in a browser, and Node never says so. Bind once, here.
    if (!cell.originals.fetch) cell.originals.fetch = typeof target.fetch === "function" ? target.fetch.bind(target) : fetchImpl;
    cell.originals.guardFetch = guardFetch;

    if (typeof target.fetch === "function") {
      target.fetch = (input, init) => cell.originals.guardFetch(input, init);
    }

    const Xhr = target.XMLHttpRequest;
    const xhrProto = Xhr?.prototype;
    if (xhrProto && typeof xhrProto.open === "function") {
      const originalOpen = xhrProto.open;
      xhrProto.open = function open(method, url, ...rest) {
        const verdict = classifyIn(cell, url, target.location?.href);
        if (!verdict.ok) {
          refuseIn(cell, "xhr", url);
          this.__llmBlocked = verdict.address;
          throw blocked(verdict.address);
        }
        this.__llmBlocked = null;
        contactIn(cell, verdict.origin);
        return originalOpen.call(this, method, url, ...rest);
      };
      const originalSend = xhrProto.send;
      if (typeof originalSend === "function") {
        xhrProto.send = function send(...args) {
          if (this?.__llmBlocked) throw blocked(this.__llmBlocked);
          if (typeof this.addEventListener === "function") {
            this.addEventListener("readystatechange", () => {
              if (!this.responseURL) return;
              const verdict = classifyIn(cell, this.responseURL, target.location?.href);
              if (!verdict.ok) {
                refuseIn(cell, "redirect", this.responseURL);
                this.abort?.();
              }
            });
          }
          return originalSend.apply(this, args);
        };
      }
    }

    for (const [name, kind] of [
      ["WebSocket", "websocket"],
      ["EventSource", "eventsource"],
    ]) {
      const Original = target[name];
      if (typeof Original !== "function") continue;
      const Refused = function RefusedSocket(url) {
        refuseIn(cell, kind, url);
        throw blocked(url);
      };
      Refused.prototype = Original.prototype;
      for (const constant of ["CONNECTING", "OPEN", "CLOSING", "CLOSED"]) {
        if (constant in Original) Refused[constant] = Original[constant];
      }
      target[name] = Refused;
    }

    const beacon = target.navigator?.sendBeacon;
    if (typeof beacon === "function") {
      const refuseBeacon = (url) => {
        refuseIn(cell, "beacon", url);
        return false;
      };
      try {
        Object.defineProperty(target.navigator, "sendBeacon", { configurable: true, writable: true, value: refuseBeacon });
      } catch {
        try {
          Object.defineProperty(Object.getPrototypeOf(target.navigator), "sendBeacon", { configurable: true, writable: true, value: refuseBeacon });
        } catch {
          /* an engine that will not allow it: the CSP's connect-src still applies */
        }
      }
    }

    for (const name of ["RTCPeerConnection", "webkitRTCPeerConnection"]) {
      if (typeof target[name] !== "function") continue;
      target[name] = function RefusedPeer() {
        refuseIn(cell, "rtc", "rtc:peer-connection");
        throw blocked("rtc:peer-connection");
      };
    }

    cell.installed = true;
  }

  if (install) patch(win);

  return {
    /** The origin everything is measured against; "" until the settings are filled in. */
    get origin() {
      return cell.origin;
    },
    /** Point the guard at a new origin (a new settings object) without re-patching. */
    setOrigin(next) {
      cell.origin = next ? addressOf(next).origin : "";
      return cell.origin;
    },
    fetch: guardFetch,
    classify: (url) => classifyIn(cell, url, win?.location?.href),
    allows: (url) => classifyIn(cell, url, win?.location?.href).ok,
    refuse: (kind, url) => refuseIn(cell, kind, url),
    patched: () => Boolean(cell.installed),
    report: () => ({
      allowed: cell.origin ? [cell.origin] : [],
      contacts: [...cell.contacts.entries()].map(([url, seen]) => ({ url, count: seen.count, first: seen.first, last: seen.last })),
      refused: cell.refusedTotal,
      refusals: cell.refusals.slice(-20),
      // What went back to where the page came from. Unless the model server is on that very
      // origin (a self-hosted box serving both), `contacted` cannot be anything but zero.
      home: {
        origin: cell.home,
        isLlmOrigin: Boolean(cell.home) && cell.home === cell.origin,
        contacted: cell.contacts.get(cell.home)?.count ?? 0,
        refused: cell.homeRefused,
      },
    }),
  };
}
