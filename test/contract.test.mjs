// The policy, as a line of text, and the contract the page ships with.
//
// Both modules are read by scripts/build.mjs and by the pane itself, so what they say is what
// ships: the policy is written into the page's meta element, and the contract's own words are
// bundled into the page and copied to network-contract.txt. These tests are about the text —
// which is to say, about what a person reading the file and a browser enforcing it are told.

import assert from "node:assert/strict";
import test from "node:test";

import { OFFICE_JS, OFFICE_JS_ORIGIN, connectSources, contentSecurityPolicy, headMeta } from "../src/core/csp.js";
import { BUNDLE_ORIGIN, URL_INVENTORY, contractComment, contractParagraphs, contractText, whyAddress } from "../src/core/contract.js";

const HASH = "c2hhMjU2LW92ZXItZm9ydHktY2hhcmFjdGVycy1vZi1iYXNlNjQtdGhhdC1pcy1hLWhhc2g=";

// ───────────────────────────────────────────────────────────────── the policy

test("the policy refuses everything it can, and pins the one script by its hash", () => {
  const policy = contentSecurityPolicy({ scriptHash: HASH });
  assert.match(policy, /^default-src 'none'/);
  assert.ok(policy.includes(`script-src 'sha256-${HASH}' ${OFFICE_JS_ORIGIN}`));
  for (const keyword of ["unsafe-inline", "unsafe-eval", "strict-dynamic", "*"]) {
    const scriptSrc = policy.split("; ").find((part) => part.startsWith("script-src"));
    assert.ok(!scriptSrc.includes(keyword), `the script policy must not name ${keyword}`);
  }
  // The prefix is optional: a caller may pass the hash either way.
  assert.equal(contentSecurityPolicy({ scriptHash: `sha256-${HASH}` }), policy);
});

test("a policy with no usable hash is refused rather than written without one", () => {
  for (const bad of [undefined, null, "", "not-base64!", "c2h0", 42]) {
    assert.throws(() => contentSecurityPolicy({ scriptHash: bad }), /needs the script's sha256 in base64/, JSON.stringify(bad));
  }
});

test("connect-src is exactly one origin when a build is pinned, and the scheme plus loopback when it is not", () => {
  assert.deepEqual(connectSources(), ["https:", "http://localhost:*", "http://127.0.0.1:*"]);
  assert.deepEqual(connectSources({ origins: ["https://llm.corp.example"] }), ["https://llm.corp.example"]);
  assert.deepEqual(connectSources({ origins: ["  https://llm.corp.example  ", ""] }), ["https://llm.corp.example"], "blank entries are dropped");
  assert.deepEqual(connectSources({ origins: [] }), ["https:", "http://localhost:*", "http://127.0.0.1:*"], "an empty pin is no pin");
  const pinned = contentSecurityPolicy({ scriptHash: HASH, origins: ["https://llm.corp.example"] });
  assert.ok(pinned.includes("connect-src https://llm.corp.example;"));
});

test("the head carries the policy, and the two statements that stop a leak before it starts", () => {
  const meta = headMeta({ scriptHash: HASH });
  assert.match(meta, /^<meta http-equiv="Content-Security-Policy" content="[^"]+" \/>/);
  assert.ok(meta.includes('<meta name="referrer" content="no-referrer" />'));
  assert.ok(meta.includes('<meta http-equiv="X-DNS-Prefetch-Control" content="off" />'));
});

// ────────────────────────────────────────────────────────────── the contract

test("every address in the page has a reason, and the reason names what it is for", () => {
  for (const entry of URL_INVENTORY) {
    const why = whyAddress(entry.url);
    assert.ok(why, `${entry.url} is in the inventory but has no reason`);
    assert.ok(why.startsWith(`${entry.kind}: `), `${entry.url}'s reason names its kind`);
  }
  // A trailing slash is the same address.
  assert.ok(whyAddress(`${OFFICE_JS_ORIGIN}/`));
  // An address nobody put in the inventory has no reason, and is not given one.
  assert.equal(whyAddress("https://cdn.example/font.woff2"), null);
  assert.equal(whyAddress(""), null);
});

test("the contract is a list of paragraphs, each with a title and a whole answer", () => {
  const parts = contractParagraphs();
  assert.ok(parts.length >= 8);
  for (const part of parts) {
    assert.equal(typeof part.id, "string");
    assert.ok(part.title.length > 5, `${part.id} has a title`);
    assert.ok(part.body.length > 80, `${part.id} says something`);
  }
  const ids = parts.map((part) => part.id);
  for (const expected of ["loads", "destinations", "contacts", "sends", "credentials", "refused", "limits", "check", "unverified"]) {
    assert.ok(ids.includes(expected), `the contract still answers "${expected}"`);
  }
  // A build with another Office.js address says the address it was built with.
  const elsewhere = contractParagraphs({ officeJs: "https://example.invalid/office.js" });
  assert.ok(elsewhere.find((part) => part.id === "loads").body.includes("https://example.invalid/office.js"));
});

test("the text file is the same contract, with the addresses listed once", () => {
  const text = contractText();
  assert.match(text, /^llm-office — the network contract\n=+\n/);
  for (const part of contractParagraphs()) assert.ok(text.includes(part.title.toUpperCase()));
  for (const entry of URL_INVENTORY) assert.ok(text.includes(entry.url), `${entry.url} is not in the contract file`);
  assert.ok(text.includes("served-from"), "where the page came from is described in words");
  assert.ok(text.includes("policy: plain http on localhost:*, 127.0.0.1:*"), "and so are the policy's permitted sources");
  assert.ok(text.includes("__PAGES_URL__"), "the contract file explains the one placeholder the manifest carries");
});

test("the comment at the top of the page is short, and says where to read the rest", () => {
  const comment = contractComment();
  assert.match(comment, /^<!--/);
  assert.match(comment, /-->$/);
  assert.ok(comment.includes(OFFICE_JS));
  assert.ok(comment.includes("network-contract.txt"));
  assert.ok(!comment.includes("Served from:"), "a build with no Pages URL claims no address");
  const served = contractComment({ pagesUrl: "https://you.github.io/llm-office/", officeJs: "https://example.invalid/office.js" });
  assert.ok(served.includes(" Served from: https://you.github.io/llm-office/"));
  assert.ok(served.includes("https://example.invalid/office.js"));
  // No double hyphen inside the comment: XML forbids it, and the manifest comment rule is the
  // same rule — a comment that cannot be parsed is worse than no comment.
  const bodyOnly = comment.slice(4, -3);
  assert.equal(bodyOnly.includes("--"), false, "the comment body contains no double hyphen");
});

test("the inert origin the bundle is named under is not a destination", () => {
  assert.match(BUNDLE_ORIGIN, /^https:\/\/bundle\.invalid$/);
  assert.match(whyAddress(BUNDLE_ORIGIN), /^inert: /);
});
