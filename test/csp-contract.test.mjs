// The page's policy and the network contract it publishes.
//
// A static page has one hard limit: the policy is written into the file at build time and
// the model server's address is chosen at run time, so `connect-src` cannot name a typed
// address. Everything else in the policy is as tight as it can be, and the contract text is
// the same sentences three readers see — the pane, the built file's comment, and
// dist/network-contract.txt. These tests pin both, because a policy that quietly loosens is
// the kind of change nobody notices.

import assert from "node:assert/strict";
import test from "node:test";
import {
  LOOPBACK_SOURCES,
  OFFICE_JS,
  OFFICE_JS_ORIGIN,
  connectSources,
  contentSecurityPolicy,
  headMeta,
} from "../src/core/csp.js";
import {
  BUNDLE_ORIGIN,
  URL_INVENTORY,
  contractComment,
  contractParagraphs,
  contractText,
  whyAddress,
} from "../src/core/contract.js";

/** A real base64 SHA-256 digest is 44 characters; the policy refuses anything shorter. */
const HASH = "Qm9ndXNoYXNoYmFzZTY0Zm9yYXRlc3Rvbmx5MTIzNDU2Nzg5MA==";

/** One directive's value from a policy string. */
function directive(policy, name) {
  const part = policy.split("; ").find((d) => d.startsWith(`${name} `));
  return part ? part.slice(name.length + 1) : null;
}

// ─────────────────────────────────────────────────────── Office.js

test("Office.js is named once, by its origin", () => {
  assert.equal(OFFICE_JS_ORIGIN, "https://appsforoffice.microsoft.com");
  assert.equal(OFFICE_JS, `${OFFICE_JS_ORIGIN}/lib/1.1/hosted/office.js`);
});

test("loopback over plain http is allowed, because that is what a laptop server looks like", () => {
  assert.deepEqual(LOOPBACK_SOURCES, ["http://localhost:*", "http://127.0.0.1:*"]);
});

// ─────────────────────────────────────────────────────── connect-src

test("by default connections are scheme-scoped: any https origin, plus loopback", () => {
  assert.deepEqual(connectSources(), ["https:", ...LOOPBACK_SOURCES]);
});

test("a pinned build names exactly the origins it was built for", () => {
  assert.deepEqual(connectSources({ origins: ["https://llm.example"] }), ["https://llm.example"]);
});

test("blank entries in a pinned list are dropped rather than widened", () => {
  assert.deepEqual(connectSources({ origins: ["  ", "", "https://a"] }), ["https://a"]);
});

test("an empty pinned list falls back to the scheme, so the page still works", () => {
  assert.deepEqual(connectSources({ origins: [] }), ["https:", ...LOOPBACK_SOURCES]);
});

// ─────────────────────────────────────────────────────── the policy

test("a policy needs the script's hash, and says what shape it wants", () => {
  assert.throws(() => contentSecurityPolicy({ scriptHash: "abc" }), /needs the script's sha256 in base64/);
  assert.throws(() => contentSecurityPolicy({}), /needs the script's sha256/);
});

test("the hash can be given with or without its algorithm prefix", () => {
  assert.equal(contentSecurityPolicy({ scriptHash: HASH }), contentSecurityPolicy({ scriptHash: `sha256-${HASH}` }));
});

test("nothing loads by default", () => {
  assert.equal(directive(contentSecurityPolicy({ scriptHash: HASH }), "default-src"), "'none'");
});

test("the one inline script is allowed by its hash, and Office.js by its origin", () => {
  const scriptSrc = directive(contentSecurityPolicy({ scriptHash: HASH }), "script-src");
  assert.match(scriptSrc, new RegExp(`'sha256-${HASH}'`));
  assert.match(scriptSrc, new RegExp(OFFICE_JS_ORIGIN));
});

test("no policy ever allows unsafe-inline or unsafe-eval for scripts", () => {
  for (const policy of [contentSecurityPolicy({ scriptHash: HASH }), contentSecurityPolicy({ scriptHash: HASH, origins: ["https://x"] })]) {
    const scriptSrc = directive(policy, "script-src");
    assert.ok(!scriptSrc.includes("unsafe-inline"));
    assert.ok(!scriptSrc.includes("unsafe-eval"));
    assert.ok(!scriptSrc.includes("strict-dynamic"));
  }
});

test("frames, workers, objects, forms and a base tag are all refused", () => {
  const policy = contentSecurityPolicy({ scriptHash: HASH });
  for (const name of ["frame-src", "child-src", "worker-src", "object-src", "form-action", "base-uri", "media-src", "manifest-src"]) {
    assert.equal(directive(policy, name), "'none'", name);
  }
});

test("images and fonts may only be data: URLs — nothing can phone home through a style", () => {
  const policy = contentSecurityPolicy({ scriptHash: HASH });
  assert.equal(directive(policy, "img-src"), "data:");
  assert.equal(directive(policy, "font-src"), "data:");
});

test("a pinned build pins connect-src and nothing else", () => {
  const pinned = contentSecurityPolicy({ scriptHash: HASH, origins: ["https://llm.example"] });
  assert.equal(directive(pinned, "connect-src"), "https://llm.example");
  assert.equal(directive(pinned, "default-src"), "'none'");
});

test("the default connect-src is the scheme, not a list of every address", () => {
  assert.equal(directive(contentSecurityPolicy({ scriptHash: HASH }), "connect-src"), "https: http://localhost:* http://127.0.0.1:*");
});

// ─────────────────────────────────────────────────────── the meta elements

test("the head carries the policy plus the two leak-plugging statements", () => {
  const head = headMeta({ scriptHash: HASH });
  assert.equal(head.split("\n").length, 3);
  assert.match(head, /<meta http-equiv="Content-Security-Policy"/);
  assert.match(head, /<meta name="referrer" content="no-referrer" \/>/);
  assert.match(head, /<meta http-equiv="X-DNS-Prefetch-Control" content="off" \/>/);
});

test("the policy in the meta tag is the policy function's output", () => {
  assert.ok(headMeta({ scriptHash: HASH }).includes(contentSecurityPolicy({ scriptHash: HASH })));
});

// ─────────────────────────────────────────────────────── the URL inventory

test("every address the built page contains is inventoried with a reason", () => {
  for (const entry of URL_INVENTORY) {
    assert.equal(typeof entry.url, "string");
    assert.equal(typeof entry.kind, "string");
    assert.ok(entry.why.length > 20, entry.url);
  }
});

test("the inventory names Office.js, its origin, and the inert bundle origin", () => {
  const urls = URL_INVENTORY.map((e) => e.url);
  assert.ok(urls.includes(OFFICE_JS));
  assert.ok(urls.includes(OFFICE_JS_ORIGIN));
  assert.ok(urls.includes(BUNDLE_ORIGIN));
});

test("an inventoried address can be explained by its reason", () => {
  assert.match(whyAddress(OFFICE_JS), /^script: /);
  assert.match(whyAddress(BUNDLE_ORIGIN), /^inert: /);
});

test("a trailing slash does not hide an inventoried address", () => {
  assert.equal(whyAddress(`${OFFICE_JS_ORIGIN}/`), whyAddress(OFFICE_JS_ORIGIN));
});

test("an address nobody wrote down has no reason, which is what the build fails on", () => {
  assert.equal(whyAddress("https://cdn.example/lib.js"), null);
});

// ─────────────────────────────────────────────────────── the contract text

test("the contract has one paragraph per claim, each with a title", () => {
  const parts = contractParagraphs();
  assert.deepEqual(parts.map((p) => p.id), [
    "loads",
    "destinations",
    "contacts",
    "sends",
    "credentials",
    "refused",
    "limits",
    "check",
    "unverified",
  ]);
  for (const part of parts) assert.ok(part.title.length > 10 && part.body.length > 100, part.id);
});

test("the contract names the Office.js address it loads", () => {
  assert.ok(contractParagraphs()[0].body.includes(OFFICE_JS));
});

test("the contract says what leaves the machine, rather than claiming nothing does", () => {
  const sends = contractParagraphs().find((p) => p.id === "sends").body;
  assert.match(sends, /The messages you type/);
  assert.match(sends, /credential as a request header/);
  assert.match(sends, /rendered PNG images/);
  assert.equal(/no data leaves/i.test(sends), false);
});

test("the contract admits what the page cannot control", () => {
  const limits = contractParagraphs().find((p) => p.id === "limits").body;
  assert.match(limits, /Whoever hosts this file sees the request for the file itself/);
  assert.match(limits, /whoever can change this file can change this contract/);
});

test("the plain-text contract is generated from those same paragraphs", () => {
  const text = contractText();
  for (const part of contractParagraphs()) assert.ok(text.includes(part.title.toUpperCase()), part.id);
});

test("the plain-text contract lists every inventoried address", () => {
  const text = contractText();
  for (const entry of URL_INVENTORY) assert.ok(text.includes(entry.url), entry.url);
});

test("the plain-text contract names the one placeholder the manifest replaces", () => {
  assert.match(contractText(), /__LLM_OFFICE_PAGES__/);
});

test("the built file's comment is short, and carries the two addresses that matter", () => {
  const comment = contractComment();
  assert.match(comment, /^<!--/);
  assert.match(comment, /-->$/);
  assert.ok(comment.includes(OFFICE_JS));
  assert.match(comment, /GET {2}\{base\}\/models/);
  assert.match(comment, /POST \{base\}\/chat\/completions/);
});

test("the comment can name the host it was served from, and says nothing when it cannot", () => {
  assert.match(contractComment({ pagesUrl: "https://pages.example/x" }), /Served from: https:\/\/pages\.example\/x/);
  assert.ok(!contractComment().includes("Served from"));
});

test("the comment never contains a doubled hyphen, which XML comments forbid", () => {
  // The manifest is XML; this text is HTML, but the same rule is applied to it so the two
  // cannot drift into a shape the build refuses.
  const comment = contractComment({ pagesUrl: "https://pages.example/x" });
  const body = comment.slice(4, -3);
  assert.equal(body.includes("--"), false);
});
