// The one manifest, and the address it is rendered for.
//
// scripts/manifest.mjs is the only code that fills in __PAGES_URL__, and two callers depend on
// it: the build, which writes dist/manifest.xml, and the sideloader, which writes the same
// bytes where a local Office looks for them. These tests are about the renderer's refusals —
// what it will not render, and why — and about where it looks for an address when nobody says.

import assert from "node:assert/strict";
import test from "node:test";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";

import {
  DEFAULT_PAGES_URL,
  PAGES_PLACEHOLDER,
  defaultPagesUrl,
  manifestId,
  manifestSource,
  normalisePagesUrl,
  pagesUrlFromRemote,
  renderManifest,
} from "../scripts/manifest.mjs";

const homes = [];
process.on("exit", () => {
  for (const home of homes) rmSync(home, { recursive: true, force: true });
});

function scratch() {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-manifest-"));
  homes.push(dir);
  return dir;
}

test("a manifest is the template with one address in it, and nothing left over", () => {
  const source = `<Id>00000000-0000-0000-0000-000000000000</Id><IconUrl>${PAGES_PLACEHOLDER}icon-16.png</IconUrl>`;
  const xml = renderManifest({ pagesUrl: "https://you.github.io/llm-office/", source });
  assert.equal(xml, `<Id>00000000-0000-0000-0000-000000000000</Id><IconUrl>https://you.github.io/llm-office/icon-16.png</IconUrl>`);
  assert.equal(manifestId(xml), "00000000-0000-0000-0000-000000000000");
  // The real template, as the build and the sideloader read it.
  assert.ok(manifestSource().includes(PAGES_PLACEHOLDER));
});

test("a manifest with no address, a stray placeholder, or no Id is refused rather than written", () => {
  assert.throws(() => renderManifest({ pagesUrl: "", source: "x" }), /a manifest needs the Pages URL to render/);
  // The address itself contains the placeholder: the check is what catches that, and it is why
  // a Pages URL with __PAGES_URL__ in its path cannot be installed.
  assert.throws(() => renderManifest({ pagesUrl: "https://you.github.io/__PAGES_URL__/", source: "<IconUrl>__PAGES_URL__icon.png</IconUrl>" }), /still contains __PAGES_URL__ after rendering/);
  assert.throws(() => manifestId("<OfficeApp></OfficeApp>"), /the manifest has no <Id> GUID/);
  assert.throws(() => manifestId("<Id>not-a-guid</Id>"), /the manifest has no <Id> GUID/);
});

test("only an https address with no query, fragment or credential is a page Office will load", () => {
  assert.equal(normalisePagesUrl("https://you.github.io/llm-office"), "https://you.github.io/llm-office/");
  assert.equal(normalisePagesUrl("https://you.github.io/llm-office/"), "https://you.github.io/llm-office/");
  assert.equal(normalisePagesUrl("https://localhost:8443"), "https://localhost:8443/");
  assert.throws(() => normalisePagesUrl("http://you.github.io/llm-office/"), /must be https, not http/);
  assert.throws(() => normalisePagesUrl("you.github.io/llm-office"), /must be the https address the bundle is served from/);
  assert.throws(() => normalisePagesUrl(""), /must be the https address/);
  assert.throws(() => normalisePagesUrl(null), /must be the https address/);
  assert.throws(() => normalisePagesUrl("https://you.github.io/x/?a=1"), /must not carry a query or a fragment/);
  assert.throws(() => normalisePagesUrl("https://you.github.io/x/#top"), /must not carry a query or a fragment/);
  assert.throws(() => normalisePagesUrl("https://user:secret@you.github.io/x/"), /must not carry a username or a password/);
});

test("a github remote becomes that repository's Pages address, and the root repo becomes the root", () => {
  assert.equal(pagesUrlFromRemote("git@github.com:Owner/repo.git"), "https://owner.github.io/repo/");
  assert.equal(pagesUrlFromRemote("https://github.com/Owner/repo"), "https://owner.github.io/repo/");
  assert.equal(pagesUrlFromRemote("https://github.com/Owner/repo.git"), "https://owner.github.io/repo/");
  assert.equal(pagesUrlFromRemote("git@github.com:owner/owner.github.io.git"), "https://owner.github.io/");
  assert.equal(pagesUrlFromRemote("https://gitlab.com/Owner/repo"), null);
  assert.equal(pagesUrlFromRemote(""), null);
  assert.equal(pagesUrlFromRemote(undefined), null);
});

test("the address comes from the variable, then package.json, then the git remote — and each refusal is skipped", () => {
  // The variable wins, and it need not be valid: an invalid one falls through to the next source.
  const withVariable = defaultPagesUrl({ env: { LLM_OFFICE_PAGES_URL: "https://pinned.example/llm/" }, local: false });
  assert.deepEqual(withVariable, { url: "https://pinned.example/llm/", source: "LLM_OFFICE_PAGES_URL" });
  const invalidVariable = defaultPagesUrl({ env: { LLM_OFFICE_PAGES_URL: "http://pinned.example/" }, local: false, remote: "git@github.com:Owner/repo.git" });
  assert.equal(invalidVariable.url, "https://owner.github.io/repo/", "the next source answers when the first is not a page");
  assert.match(invalidVariable.source, /origin remote/);

  // package.json's homepage, in a checkout with no git remote to read.
  const root = scratch();
  writeFileSync(join(root, "package.json"), JSON.stringify({ homepage: "https://home.example/llm/" }), "utf8");
  assert.deepEqual(defaultPagesUrl({ root, env: {}, remote: null }), { url: "https://home.example/llm/", source: "package.json homepage" });

  // A homepage that is not a string is not a source.
  writeFileSync(join(root, "package.json"), JSON.stringify({ homepage: 42 }), "utf8");
  assert.equal(defaultPagesUrl({ root, env: {}, remote: null }), null);

  // A package.json that is not there at all: the checkout still has no address, and nothing throws.
  const empty = scratch();
  mkdirSync(join(empty, "src"), { recursive: true });
  assert.equal(defaultPagesUrl({ root: empty, env: {}, remote: null }), null);
  // With no remote injected either, the checkout is asked for one — and a folder that is not a
  // git repository is an answer of "nothing", not an error.
  assert.equal(defaultPagesUrl({ root: empty, env: {} }), null);
  assert.equal(DEFAULT_PAGES_URL, "https://your-github-user.github.io/llm-office/", "the placeholder is obviously not a host");
});
