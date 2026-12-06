// C4, C5 and the parts of the spec about what ships: the built bundle is the one this
// tree produces, it is plain static files, it names no vendor, no endpoint and no key,
// its policy is what it claims, and its manifests point at one placeholder.
//
// The forbidden names are assembled from fragments on purpose: this file is inside the
// repository it scans, and a test that contained the word it forbids would fail itself.

import assert from "node:assert/strict";
import test from "node:test";
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync } from "node:fs";
import { createHash } from "node:crypto";
import { join, relative } from "node:path";
import { tmpdir } from "node:os";
import {
  LANDING_DETECT_SCRIPT,
  LANDING_PAGE,
  MANIFEST_FILE,
  MANIFEST_HOSTS,
  OUTLOOK_MANIFEST_FILE,
  PAGE,
  PAGES_PLACEHOLDER,
  ROOT,
  build,
  landingPolicy,
  normalisePagesUrl,
} from "../scripts/build.mjs";
import { contentSecurityPolicy, OFFICE_JS, OFFICE_JS_ORIGIN } from "../src/core/csp.js";
import { BUNDLE_ORIGIN, URL_INVENTORY } from "../src/core/contract.js";

const scratch = mkdtempSync(join(tmpdir(), "llm-office-test-"));
process.on("exit", () => rmSync(scratch, { recursive: true, force: true }));

const fresh = build({ outDir: join(scratch, "fresh") });
const page = readFileSync(join(scratch, "fresh", PAGE), "utf8");
const landing = readFileSync(join(scratch, "fresh", LANDING_PAGE), "utf8");
const distDir = join(ROOT, "dist");

/** The one inline script, exactly as the browser's hash function sees it. */
function inlineScript(html) {
  const match = html.match(/<script type="module">([\s\S]*?)<\/script>/);
  return match ? match[1] : null;
}

function cspOf(html) {
  const match = html.match(/<meta http-equiv="Content-Security-Policy" content="([^"]+)"/);
  return match ? match[1] : null;
}

const urlsIn = (text) => [...text.matchAll(/https?:\/\/[^\s"'<>)]+/g)].map((match) => match[0].replace(/[;,.]$/, ""));

// ─────────────────────────────────────────────────────────── C5: a static bundle

test("dist/ is exactly what this tree builds, byte for byte", () => {
  const built = readdirSync(join(scratch, "fresh")).sort();
  const committed = readdirSync(distDir).sort();
  assert.deepEqual(committed, built, "dist/ holds the same files as a fresh build");
  for (const file of built) {
    const a = readFileSync(join(scratch, "fresh", file));
    const b = readFileSync(join(distDir, file));
    assert.ok(a.equals(b), `dist/${file} differs from a fresh build — run npm run build`);
  }
});

test("the bundle is plain static files: html, xml, png and a text note", () => {
  const files = readdirSync(join(scratch, "fresh"));
  const allowed = /\.(html|xml|png|txt)$/;
  for (const file of files) assert.match(file, allowed, `${file} is not something a static host serves`);
  assert.ok(files.includes(LANDING_PAGE), "the bundle carries index.html (landing page)");
  assert.ok(files.includes(PAGE), "the bundle carries taskpane.html (the pane)");
  assert.ok(files.includes("network-contract.txt"));
  assert.ok(files.includes(MANIFEST_FILE), "the bundle carries manifest.xml");
  for (const size of [16, 32, 80]) assert.ok(statSync(join(scratch, "fresh", `icon-${size}.png`)).size > 0);
});

test("the public landing page (index.html) makes zero external requests, shows logo & diagrams, and redirects Office requests to taskpane.html", () => {
  // Zero external scripts (never loads Office.js for casual browser visitors) and zero external stylesheets.
  const external = [...landing.matchAll(/<script\b[^>]*\bsrc="([^"]+)"/g)].map((m) => m[1]);
  assert.deepEqual(external, [], "landing page must not load any external script");
  assert.ok(!landing.includes(OFFICE_JS), "landing page must not reference Office.js");
  assert.ok(!landing.includes('<link rel="stylesheet"'), "landing page inlines its stylesheet");
  assert.ok(!landing.includes("www.w3.org"), "landing page SVGs carry no xmlns URL");

  // Strict CSP hash-pins the tiny Office detection script and refuses all outbound network calls.
  const csp = cspOf(landing);
  const digest = `sha256-${createHash("sha256").update(LANDING_DETECT_SCRIPT, "utf8").digest("base64")}`;
  assert.equal(csp, landingPolicy({ scriptHash: digest }));
  assert.ok(!csp.includes("connect-src"), "landing page CSP allows no outbound connections");

  // Content & visual showcase checks.
  assert.ok(landing.includes('class="hero-name">llm-office</h1>'), "hero puts project name front and centre");
  assert.ok(landing.includes('id="llm-logo-tile"'), "hero renders the official llm-office logo SVG");
  assert.equal([...landing.matchAll(/class="diagram-svg"/g)].length, 4, "landing page includes all four colour SVG diagrams");
  for (const href of ["./taskpane.html", "./manifest.xml", "./manifest-outlook.xml", "./network-contract.txt"]) {
    assert.ok(landing.includes(`href="${href}"`), `landing page links to ${href}`);
  }

  // Exercise the Office-vs-browser detector across all 5 runtime environments.
  const runDetect = ({ external = {}, framed = false, search = "", hash = "" } = {}) => {
    let redirectedTo = null;
    const win = {
      external,
      location: { search, hash, replace(target) { redirectedTo = target; } },
    };
    win.self = win;
    win.top = framed ? {} : win;
    new Function("window", LANDING_DETECT_SCRIPT)(win);
    return redirectedTo;
  };
  assert.equal(runDetect(), null, "normal browser stays on landing page");
  assert.equal(runDetect({ external: { GetContext() {} } }), "./taskpane.html", "desktop Office WebView redirects via GetContext");
  assert.equal(runDetect({ framed: true }), "./taskpane.html", "Office on the web iframe redirects");
  assert.equal(runDetect({ search: "?_host_Info=Excel$Mac$16.0" }), "./taskpane.html?_host_Info=Excel$Mac$16.0", "Office _host_Info redirects preserving query");
  assert.equal(runDetect({ hash: "#in=office" }), "./taskpane.html#in=office", "explicit #office hash redirects preserving hash");
});

test("the page has one external script (Office.js), one inline script, and no stylesheet link", () => {
  const external = [...page.matchAll(/<script\b[^>]*\bsrc="([^"]+)"/g)].map((match) => match[1]);
  assert.deepEqual(external, [OFFICE_JS]);
  const inline = inlineScript(page);
  assert.ok(inline && inline.length > 1000, "the pane's script is inlined");
  assert.ok(!page.includes("<link rel=\"stylesheet\""), "the stylesheet is inlined, not linked");
  assert.ok(page.includes("module") && page.includes("__llmDefine("), "the module graph is in the one script");
});

test("no module import survives into the bundle", () => {
  const script = inlineScript(page);
  assert.ok(!/^[ \t]*import\s/m.test(script), "an import statement survived the build");
  assert.ok(!/^[ \t]*export\s/m.test(script), "an export statement survived the build");
});

// ─────────────────────────────────────────────────────────── the policy

test("the policy is first, and it is the policy this tree computes", () => {
  const csp = cspOf(page);
  assert.ok(csp, "the page carries a Content-Security-Policy meta element");
  const digest = createHash("sha256").update(inlineScript(page), "utf8").digest("base64");
  assert.equal(csp, contentSecurityPolicy({ scriptHash: digest }));
  // Before anything that could make a request: the meta tag is earlier in the file than
  // the first script tag.
  assert.ok(page.indexOf("Content-Security-Policy") < page.indexOf("<script"), "the policy comes before the first script");
});

test("the policy refuses what a static page can refuse", () => {
  const csp = cspOf(page);
  for (const directive of [
    "default-src 'none'",
    "style-src 'unsafe-inline'",
    "img-src data:",
    "font-src data:",
    "frame-src 'none'",
    "child-src 'none'",
    "worker-src 'none'",
    "media-src 'none'",
    "object-src 'none'",
    "form-action 'none'",
    "base-uri 'none'",
  ]) {
    assert.ok(csp.includes(directive), `the policy is missing ${directive}`);
  }
  const scriptSrc = csp.split(";").map((part) => part.trim()).find((part) => part.startsWith("script-src"));
  assert.ok(!scriptSrc.includes("unsafe-inline"), "no inline script by keyword");
  assert.ok(!scriptSrc.includes("unsafe-eval"), "no eval");
  assert.match(scriptSrc, /^script-src 'sha256-[A-Za-z0-9+/=]+' https:\/\/appsforoffice\.microsoft\.com$/);
  const connect = csp.split(";").map((part) => part.trim()).find((part) => part.startsWith("connect-src"));
  assert.ok(!connect.includes("*;") && connect.split(" ").length > 1, "connect-src names sources rather than allowing everything");
});

test("a pinned build narrows connect-src to the origin it was built for", () => {
  const pinned = build({ outDir: join(scratch, "pinned"), origins: ["https://llm.corp.example"] });
  const csp = cspOf(readFileSync(pinned.page, "utf8"));
  const connect = csp.split(";").map((part) => part.trim()).find((part) => part.startsWith("connect-src"));
  assert.equal(connect, "connect-src https://llm.corp.example");
});

// ─────────────────────────────────────────────────────────── C4: no vendor, no endpoint

const FORBIDDEN = [
  { why: "the sibling project's name", pattern: new RegExp(`\\b${"el"}${"m"}\\b`, "i") },
  { why: "the sibling project's prefix", pattern: new RegExp(`\\b${"el"}${"m"}[-_.]`, "i") },
  { why: "the city", pattern: new RegExp(`${"edin"}${"burgh"}`, "i") },
  { why: "the university domain", pattern: new RegExp(`${"ed"}\\.${"ac"}\\.${"uk"}`, "i") },
];

/** Every text file that ships or builds the add-in. Binaries and .git are skipped. */
function textFiles(dir = ROOT, out = []) {
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    // ".pi" is the docs tool("'")s machine-local cache (it ignores itself); .git and
    // node_modules are not source either. Everything else a fresh clone contains is scanned.
    if (entry.name === ".git" || entry.name === ".pi" || entry.name === ".pi-subagents" || entry.name === "node_modules") continue;
    const full = join(dir, entry.name);
    if (entry.isDirectory()) textFiles(full, out);
    else if (!/\.(png|zip|ico|woff2?)$/.test(entry.name)) out.push(full);
  }
  return out;
}

// The one exception: the author's credit. The licence obliges every derived work to carry
// this line, so the repository has to be able to state it — in the licence and in the README,
// spelled exactly like this, and nowhere else. It never reaches the bundle.
const AUTHOR_CREDIT = `Robert Currie <rob.currie@${"ed"}.${"ac"}.${"uk"}>`;
const CREDIT_FILES = new Set(["LICENSE", "README.md"]);

test("no file in the repository or the bundle mentions the sibling project, its city or its domain", () => {
  const offenders = [];
  for (const file of textFiles()) {
    const name = relative(ROOT, file);
    let text = readFileSync(file, "utf8");
    if (CREDIT_FILES.has(name)) text = text.replaceAll(AUTHOR_CREDIT, "");
    for (const { why, pattern } of FORBIDDEN) if (pattern.test(text)) offenders.push(`${name} — ${why}`);
  }
  assert.deepEqual(offenders, []);
});

test("no file in the repository carries an AI contributor stamp", () => {
  const aiStamps = [
    new RegExp(`^Co-Authored-By:.*(${"clau"}${"de"}|${"anthr"}${"opic"}|noreply@${"anthr"}${"opic"}\\.com)`, "im"),
    new RegExp(`Generated with \\[?${"Clau"}${"de"}`, "i"),
  ];
  const offenders = [];
  for (const file of textFiles()) {
    const name = relative(ROOT, file);
    const text = readFileSync(file, "utf8");
    for (const re of aiStamps) if (re.test(text)) offenders.push(name);
  }
  assert.deepEqual(offenders, []);
});

test("the licence asks derived works to thank the author and keep the logo, and the README says so", () => {
  const licence = readFileSync(join(ROOT, "LICENSE"), "utf8");
  assert.ok(licence.includes(`Copyright (c) 2026 ${AUTHOR_CREDIT}`), "the licence names its copyright holder");
  assert.match(licence, /Every Derived Work must thank the author/, "the thanks condition");
  assert.ok(licence.includes(`exactly as "${AUTHOR_CREDIT}"`), "the thanks condition spells out the credit line");
  assert.match(licence, /Every Derived Work must keep the llm-office logo/, "the logo condition");
  for (const word of ["fork", "re-make", "re-hash", "directly inspired"]) assert.ok(licence.includes(word), `the licence covers a ${word}`);
  // The files the logo condition points at exist, so the condition can be met.
  for (const file of ["assets/logo.svg", "assets/logo-small.svg", "assets/logo-recipe.md"]) {
    assert.ok(licence.includes(file), `the licence names ${file}`);
    assert.ok(statSync(join(ROOT, file)).size > 0, `${file} exists`);
  }
  const readme = readFileSync(join(ROOT, "README.md"), "utf8");
  assert.ok(readme.includes(AUTHOR_CREDIT) && readme.includes("](LICENSE)"), "the README credits the author and links the licence");
  const manifest = JSON.parse(readFileSync(join(ROOT, "package.json"), "utf8"));
  assert.equal(manifest.license, "SEE LICENSE IN LICENSE");
});

test("the page contains no address but the ones in the inventory", () => {
  const allowed = new Set(URL_INVENTORY.map((entry) => entry.url));
  // The build's placeholder Pages URL, the two CSP loopback sources, and the seven standard
  // OOXML XML namespace URIs required by Word's insertOoxml flat-OPC format (never fetched)
  // are the only other strings that look like addresses, and each is accounted for here.
  const ooxmlNamespaces = [
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://schemas.openxmlformats.org/drawingml/2006/main",
    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "http://schemas.microsoft.com/office/2006/xmlPackage",
    "http://schemas.openxmlformats.org/package/2006/relationships",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  ];
  const extra = [fresh.pagesUrl, fresh.pagesUrl.replace(/\/$/, ""), "http://localhost:*", "http://127.0.0.1:*", `${BUNDLE_ORIGIN}/`, ...ooxmlNamespaces];
  for (const url of extra) allowed.add(url);
  const unknown = urlsIn(page).filter((url) => !allowed.has(url) && ![...allowed].some((known) => url.startsWith(known)));
  assert.deepEqual(unknown, [], "an address is in the page that the inventory does not explain");
});

test("network-contract.txt names the destinations, and only destinations; the README section names them too", () => {
  // C7, as a test rather than a promise: the shipped contract file is build output, and it is
  // the list of places the page can reach. An address belongs in it only if the page can be
  // sent there — Office.js and the inert bundle origin — because the contract's own words are
  // bundled into the page, so a stale line would ship the address it documents and claim the
  // page contacts something it has no route to. The host this file was fetched from and the
  // policy's permitted sources are described in the contract in words instead, and the
  // manifests carry the one Pages address the build fills in.
  const contract = readFileSync(join(scratch, "fresh", "network-contract.txt"), "utf8");
  const inventoried = URL_INVENTORY.map((entry) => entry.url);
  for (const url of inventoried) assert.ok(contract.includes(url), `network-contract.txt does not name ${url}`);
  const notADestination = urlsIn(contract).filter((url) => !inventoried.some((known) => url.startsWith(known)));
  assert.deepEqual(notADestination, [], "network-contract.txt names an address the bundle cannot contact");
  // The page cannot reach the host it came from as a destination, but it does name it, so the
  // contract has to account for it in words a reader can follow.
  assert.ok(/served-from/.test(contract), "network-contract.txt does not say where the page itself comes from");
  assert.ok(/connect-src/.test(contract), "network-contract.txt does not mention the policy's permitted sources");
  assert.ok(/rendered PNG images/.test(contract), "network-contract.txt must disclose that vision captures can send rendered PNG images");

  const readme = readFileSync(join(ROOT, "README.md"), "utf8");
  assert.ok(
    readme.includes("## Network destinations and what is unverified"),
    "the README has a 'Network destinations and what is unverified' section",
  );
  for (const entry of URL_INVENTORY) assert.ok(readme.includes(entry.url), `the README does not name ${entry.url}`);
  assert.ok(readme.includes(fresh.pagesUrl) || readme.includes("https://<user>.github.io/<repo>/"), "the README names the Pages origin");
  for (const forbidden of ["www.w3.org"]) {
    assert.ok(!page.includes(forbidden), `${forbidden} is in the page, and nothing in the pane uses it`);
  }
});

test("no key, token or username is baked into the bundle", () => {
  // Nothing that looks like a credential, and no default credential field with a value.
  for (const pattern of [/\bsk-[A-Za-z0-9]{10,}/, /\bBearer [A-Za-z0-9._-]{10,}/, /api[_-]?key\s*[:=]\s*["'][A-Za-z0-9._+/=-]{8,}["']/i]) {
    assert.ok(!pattern.test(page), `the page carries something that looks like a credential: ${pattern}`);
  }
});

test("the page does not name a model server of its own", () => {
  // The settings screen starts empty: no default base URL, no default model id.
  assert.ok(!/api\.openai\.com|anthropic\.com|generativelanguage|openrouter\.ai/.test(page));
  const settings = readFileSync(join(ROOT, "src/core/settings.js"), "utf8");
  const defaults = settings.match(/export const DEFAULTS = Object\.freeze\(\{([\s\S]*?)\}\)/);
  assert.ok(defaults);
  assert.match(defaults[1], /baseUrl: ""/);
  assert.match(defaults[1], /model: ""/);
});

test("nothing depends on a server of ours: no runtime to install, and self-hosting is optional and static", () => {
  const pkg = JSON.parse(readFileSync(join(ROOT, "package.json"), "utf8"));
  assert.equal(pkg.dependencies, undefined);
  assert.equal(pkg.devDependencies, undefined);
  for (const script of Object.keys(pkg.scripts)) {
    assert.ok(!/^(start|dev)$/.test(script), `package.json has a "${script}" script: the add-in must not need one`);
  }
  const files = textFiles().map((file) => relative(ROOT, file));
  assert.deepEqual(files.filter((file) => file.endsWith(".go") || file === "go.sum" || file === "go.mod"), []);
  assert.ok(!files.some((file) => file.startsWith("server/")), "no server/ directory");
  // Two things in the repository listen on a socket: the test stub, and the optional
  // self-hosting server, which hands out the built files and nothing else — it has no route
  // that accepts data, and the pane it serves is the same static page GitHub Pages serves.
  const listeners = files.filter((file) => !file.startsWith("test/") && readFileSync(join(ROOT, file), "utf8").includes(".listen("));
  assert.deepEqual(listeners.sort(), ["scripts/serve.mjs", "support/stub-server.mjs"]);
  const serve = readFileSync(join(ROOT, "scripts/serve.mjs"), "utf8");
  assert.ok(serve.includes('res.setHeader("allow", "GET, HEAD")'), "the self-hosting server answers GET and HEAD only");
  assert.ok(!/set-cookie/i.test(serve), "and never sets a cookie");
});

test("zero external JS, npm, or third-party package dependencies anywhere in the repo", () => {
  const pkg = JSON.parse(readFileSync(join(ROOT, "package.json"), "utf8"));
  for (const field of ["dependencies", "devDependencies", "peerDependencies", "optionalDependencies", "bundledDependencies"]) {
    assert.equal(pkg[field], undefined, `package.json must not declare ${field}`);
  }
  for (const lockOrVendor of [
    "package-lock.json",
    "npm-shrinkwrap.json",
    "yarn.lock",
    "pnpm-lock.yaml",
    "bun.lock",
    "bun.lockb",
    "node_modules",
    "requirements.txt",
    "pyproject.toml",
    "Cargo.toml",
    "Gemfile",
  ]) {
    assert.equal(existsSync(join(ROOT, lockOrVendor)), false, `unexpected dependency artifact: ${lockOrVendor}`);
  }
  // Every JS/MJS/CJS file in src/, scripts/, test/, and support/ may import only relative
  // paths or Node.js built-ins (node:*); src/ may import only relative paths.
  const jsFiles = textFiles().filter((file) => /\.(?:m?js|cjs)$/.test(file));
  const offenders = [];
  const importRe = /(?:^|\n)[ \t]*(?:import|export)[ \t]+(?:[^;'"\n]+(?:\n[^;'"\n]+){0,20}[ \t]+from[ \t]+)?["']([^"'\n]+)["']|\b(?:import|require)\s*\(\s*["']([^"'\n]+)["']\s*\)/g;
  for (const file of jsFiles) {
    const rel = relative(ROOT, file);
    const text = readFileSync(file, "utf8");
    for (const m of text.matchAll(importRe)) {
      const spec = m[1] || m[2];
      if (!spec) continue;
      if (spec.startsWith("./") || spec.startsWith("../")) continue;
      if (!rel.startsWith("src/") && spec.startsWith("node:")) continue;
      offenders.push(`${rel} -> ${spec}`);
    }
  }
  assert.deepEqual(offenders, [], "external or bare module imports are forbidden");
});

test("local storage is written in one place, under one key", () => {
  const files = textFiles().filter((file) => file.endsWith(".js") && relative(ROOT, file).startsWith("src/"));
  const writers = files.filter((file) => /setItem\s*[?]?\.?\s*\(/.test(readFileSync(file, "utf8")));
  assert.deepEqual(
    writers.map((file) => relative(ROOT, file)),
    ["src/core/settings.js"],
  );
  const settings = readFileSync(join(ROOT, "src/core/settings.js"), "utf8");
  assert.equal([...settings.matchAll(/STORAGE_KEY = "([^"]+)"/g)].length, 1);
});

test("the build is deterministic: two builds of one tree are one bundle", () => {
  const again = build({ outDir: join(scratch, "again") });
  assert.equal(fresh.raw, again.raw);
  assert.ok(readFileSync(fresh.page).equals(readFileSync(again.page)));
});

// ─────────────────────────────────────────────────────────── C1: the one manifest

/** Every tag closed in order, attributes quoted, nothing that looks like markup left over. */
function assertWellFormed(xml, what) {
  // XML forbids a double hyphen inside a comment, which is why this is checked before the
  // comments are stripped: `npm run build -- --pages` in a comment makes the whole manifest
  // unparseable for Office while looking perfectly sensible in a diff.
  for (const comment of xml.matchAll(/<!--([\s\S]*?)-->/g)) {
    assert.ok(!comment[1].includes("--"), `${what}: a comment contains a double hyphen — ${comment[1].trim().slice(0, 60)}`);
  }
  const body = xml.replace(/<!--[\s\S]*?-->/g, "").replace(/<\?[\s\S]*?\?>/g, "");
  const stack = [];
  const tag = /<(\/?)([A-Za-z_:][\w.:-]*)((?:\s+[A-Za-z_:][\w.:-]*\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g;
  let at = 0;
  for (const match of body.matchAll(tag)) {
    const between = body.slice(at, match.index);
    assert.ok(!/[<>]/.test(between), `${what}: text that is not markup — ${between.trim().slice(0, 60)}`);
    at = match.index + match[0].length;
    const [, closing, name, , selfClosing] = match;
    if (closing) assert.equal(stack.pop(), name, `${what}: </${name}> closes nothing`);
    else if (!selfClosing) stack.push(name);
  }
  assert.ok(!body.slice(at).includes("<"), `${what}: markup after the last tag`);
  assert.deepEqual(stack, [], `${what}: every element is closed`);
}

test("the repository and dist/ hold the TaskPaneApp manifest (manifest.xml) and Outlook MailApp manifest (manifest-outlook.xml)", () => {
  const manifests = textFiles()
    .map((file) => relative(ROOT, file))
    .filter((file) => file.endsWith(".xml"))
    .sort();
  assert.deepEqual(manifests, ["dist/manifest-outlook.xml", "dist/manifest.xml", "manifests/manifest-outlook.xml", "manifests/manifest.xml"]);
  const built = readdirSync(join(scratch, "fresh"));
  assert.equal(built.filter((file) => file.endsWith(".xml")).length, 2, "the bundle carries manifest.xml and manifest-outlook.xml");
  assert.ok(built.includes(MANIFEST_FILE));
  assert.ok(built.includes(OUTLOOK_MANIFEST_FILE));

  const outlookXml = readFileSync(join(scratch, "fresh", OUTLOOK_MANIFEST_FILE), "utf8");
  assert.match(outlookXml, /^<\?xml version="1\.0" encoding="UTF-8" standalone="yes"\?>/);
  assertWellFormed(outlookXml, OUTLOOK_MANIFEST_FILE);
  assert.ok(outlookXml.includes('xsi:type="MailApp"'), "manifest-outlook.xml is a MailApp manifest");
  assert.ok(outlookXml.includes('<Host Name="Mailbox" />'), "manifest-outlook.xml targets Mailbox");
  assert.ok(!outlookXml.includes(PAGES_PLACEHOLDER), "manifest-outlook.xml has no unrendered placeholder");
});

test("the one manifest is well-formed XML for a task pane, and declares all three hosts", () => {
  const xml = readFileSync(join(scratch, "fresh", MANIFEST_FILE), "utf8");
  assert.match(xml, /^<\?xml version="1\.0" encoding="UTF-8" standalone="yes"\?>/);
  assertWellFormed(xml, MANIFEST_FILE);
  assert.ok(xml.includes("<OfficeApp "), "manifest.xml is an Office add-in manifest");
  assert.ok(xml.includes('xsi:type="TaskPaneApp"'));
  assert.match(xml, /<Id>[0-9a-f-]{36}<\/Id>/, "manifest.xml has one GUID");
  assert.ok(xml.includes('xsi:type="ShowTaskpane"'), "manifest.xml opens the pane");

  // The Hosts element: all three, which is what one manifest is for.
  const hosts = xml.match(/<Hosts>([\s\S]*?)<\/Hosts>/);
  assert.ok(hosts, "manifest.xml has a Hosts element");
  const baseHosts = [...hosts[1].matchAll(/<Host Name="([^"]+)" \/>/g)].map((match) => match[1]);
  assert.deepEqual(baseHosts, MANIFEST_HOSTS);

  // And a ribbon button for each of them in VersionOverrides.
  const versionOverrides = xml.slice(xml.indexOf("<VersionOverrides"));
  const overrideHosts = [...versionOverrides.matchAll(/<Host xsi:type="([^"]+)">([\s\S]*?)<\/Host>/g)];
  assert.deepEqual(overrideHosts.map((match) => match[1]), MANIFEST_HOSTS);
  for (const [, hostName, block] of overrideHosts) {
    assert.ok(block.includes('xsi:type="PrimaryCommandSurface"'), `${hostName} has a ribbon surface`);
    assert.ok(block.includes('xsi:type="Button"'), `${hostName} has a button`);
    assert.ok(block.includes('xsi:type="ShowTaskpane"'), `${hostName} opens the pane`);
  }
  // Ids Office insists are unique across the manifest: one group, one control, one pane id.
  for (const pattern of [/<Group id="([^"]+)"/g, /<Control xsi:type="Button" id="([^"]+)"/g, /<TaskpaneId>([^<]+)<\/TaskpaneId>/g]) {
    const ids = [...xml.matchAll(pattern)].map((match) => match[1]);
    assert.equal(ids.length, 3);
    assert.equal(new Set(ids).size, 3, `the ids ${ids.join(", ")} repeat`);
  }
  // No host-specific requirement set: Office reads a Set as "needed by every host".
  assert.ok(!/<Set Name="(Excel|Word|PowerPoint)Api"/.test(xml), "manifest.xml names no one host's requirement set");
});

test("the one manifest points at the one Pages URL placeholder, plus Microsoft's Office.js", () => {
  const xml = readFileSync(join(scratch, "fresh", MANIFEST_FILE), "utf8");
  const source = readFileSync(join(ROOT, "manifests", MANIFEST_FILE), "utf8");
  // The source carries the placeholder; the built copy carries its value and says so.
  assert.ok(source.includes(PAGES_PLACEHOLDER), "the template has the placeholder");
  assert.ok(!xml.includes(PAGES_PLACEHOLDER), "the built copy has no placeholder token left");
  assert.ok(xml.includes(`${fresh.pagesUrl}${PAGE}`), "the pane is the Pages URL's taskpane.html");
  assert.ok(xml.includes(`<SupportUrl DefaultValue="${fresh.pagesUrl}" />`), "SupportUrl opens the public landing page");
  assert.match(xml, /PLACEHOLDER: run the build again with your Pages URL/, "the built copy marks the placeholder as one");

  const addresses = urlsIn(xml);
  assert.ok(addresses.length > 0);
  for (const address of addresses) {
    assert.ok(
      address.startsWith(fresh.pagesUrl) || address === OFFICE_JS || address.startsWith("http://schemas.microsoft.com/office/") || address.startsWith("http://www.w3.org/"),
      `manifest.xml contains an address nobody explained: ${address}`,
    );
  }
  // Office.js is the page's to load, not the manifest's; the manifest says so, and names it.
  assert.ok(xml.includes(OFFICE_JS), "manifest.xml names Microsoft's Office.js");
  assert.ok(/Office\.js is loaded by the page, not by a manifest/.test(xml), "manifest.xml says the manifest does not load it");
});

test("--pages must be https and absolute, so a page cannot be sideloaded from nowhere", () => {
  assert.equal(normalisePagesUrl("https://you.github.io/llm-office"), "https://you.github.io/llm-office/");
  assert.equal(normalisePagesUrl("https://you.github.io/llm-office/"), "https://you.github.io/llm-office/");
  assert.throws(() => normalisePagesUrl("http://you.github.io/llm-office/"), /https/);
  assert.throws(() => normalisePagesUrl("you.github.io/llm-office"), /https address/);
  assert.throws(() => normalisePagesUrl("https://you.github.io/llm-office/?x=1"), /query/);
});
