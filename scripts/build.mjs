#!/usr/bin/env node
// The build: the whole add-in as one static file, plus the one manifest, the icons and the
// contract, in dist/. Nothing here is needed at run time — this is the step that makes
// the run time unnecessary.
//
//   npm run build                                    # dist/, with the Pages URL placeholder
//   npm run build -- --pages https://you.github.io/llm-office/
//   npm run build -- --connect-origin https://llm.corp.example
//   npm run build -- --check                         # rebuild into a temp dir and compare
//
// Why a bundler at all: the source is plain ES modules, and a page on somebody else's
// static host has no server to serve them. One file means one script, which means the
// CSP can name it by the hash of its bytes. Each module keeps its own scope (an async
// function, so a top-level await works) and its imports become registry lookups.
//
// No build dependency, and nothing at run time comes from outside: Office.js is loaded
// from Microsoft's CDN because Office requires it, and that is the only external script.

import { readFileSync, writeFileSync, mkdirSync, rmSync, readdirSync, existsSync } from "node:fs";
import { gzipSync } from "node:zlib";
import { createHash } from "node:crypto";
import { join, dirname, relative, resolve } from "node:path";
import { tmpdir } from "node:os";
import { fileURLToPath } from "node:url";
import { headMeta, OFFICE_JS } from "../src/core/csp.js";
import { BUNDLE_ORIGIN, contractComment, contractText } from "../src/core/contract.js";
import { ICON_SIZES, icon } from "./icons.mjs";
import { LOGO_MARK_SVG } from "../src/ui/logo.js";
import { DEFAULT_PAGES_URL, MANIFEST_FILE, OUTLOOK_MANIFEST_FILE, PAGES_PLACEHOLDER, manifestSource, normalisePagesUrl, outlookManifestSource, renderManifest } from "./manifest.mjs";

// The manifest is one template with one parameter, shared with scripts/sideload.mjs, so the
// copy Pages serves and the copy a machine sideloads cannot say different things.
export { DEFAULT_PAGES_URL, MANIFEST_FILE, OUTLOOK_MANIFEST_FILE, PAGES_PLACEHOLDER, normalisePagesUrl };

export const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
export const PAGE = "taskpane.html";
export const LANDING_PAGE = "index.html";
/** The three hosts dist/manifest.xml declares, in the order the manifest lists them. */
export const MANIFEST_HOSTS = ["Workbook", "Document", "Presentation"];

/**
 * Synchronous 0 ms Office container detector for dist/index.html.
 * Regular browser visitors stay on the landing page with zero network requests (never loading
 * Office.js); legacy sideloaded manifests that still point at /index.html redirect straight to
 * ./taskpane.html inside desktop Office (window.external.GetContext), Office on the web (iframe),
 * or when carrying Office's _host_Info / office hint.
 */
export const LANDING_DETECT_SCRIPT = `(function(){var e=window.external,d=Boolean(e&&typeof e.GetContext==="function"),w=window.self!==window.top,q=window.location.search||"",h=window.location.hash||"",t=/[?&](?:_host_Info|in=office)\\b/i.test(q)||/#.*office/i.test(h);if(d||w||t)window.location.replace("./${PAGE}"+q+h);})();`;

// ───────────────────────────────────────────────────────────────────── module graph

const STATIC_IMPORT = /^[ \t]*import\s*\{([\s\S]*?)\}[ \t]*from[ \t]*(["'])([^"']+)\2[ \t]*;?/gm;
const BARE_IMPORT = /^[ \t]*import[ \t]*(["'])([^"']+)\1[ \t]*;?/gm;
const EXPORT_REEXPORT = /^[ \t]*export[ \t]*\{([^}]*)\}[ \t]*from[ \t]*(["'])([^"']+)\2[ \t]*;?/gm;
const EXPORT_LIST = /^[ \t]*export[ \t]*\{([^}]*)\}[ \t]*;?/gm;
const EXPORT_STAR = /^[ \t]*export[ \t]*\*[ \t]*from[ \t]*(["'])([^"']+)\1[ \t]*;?/gm;
const EXPORT_DECL = /^[ \t]*export[ \t]+(async[ \t]+function[ \t]*\*?|function[ \t]*\*?|class|const|let|var)[ \t]+([A-Za-z_$][\w$]*)/gm;
const DYNAMIC_IMPORT = /\bimport\s*\(\s*(["'])([^"']+)\1\s*\)/g;
const META_URL = /\bimport\.meta\.url\b/g;

/** A specifier as a repository path, the way `new URL(spec, from)` would resolve it. */
export function resolveSpecifier(spec, from) {
  if (!spec.startsWith(".")) throw new Error(`${from} imports "${spec}", which a one-file build cannot resolve`);
  return new URL(spec, `${BUNDLE_ORIGIN}/${from}`).pathname.replace(/^\/+/, "");
}

const bindings = (list) =>
  list
    .split(",")
    .map((part) => part.trim())
    .filter(Boolean)
    .map((part) => {
      const [from, to] = part.split(/\s+as\s+/).map((s) => s.trim());
      return { from, to: to ?? from };
    });

/**
 * One module as a function body: imports become registry lookups, exports are collected
 * at the end. Anything this cannot handle is an error rather than a silent difference
 * from the source.
 */
export function transformModule(source, key) {
  const exported = new Map();
  const stars = [];
  let reexports = 0;
  let body = source;

  body = body.replace(EXPORT_STAR, (_whole, _quote, spec) => {
    const name = `__llmStar${stars.length}`;
    stars.push(name);
    return `const ${name} = await __llmRequire(${JSON.stringify(resolveSpecifier(spec, key))});`;
  });
  body = body.replace(EXPORT_REEXPORT, (_whole, list, _quote, spec) => {
    const name = `__llmRe${reexports}`;
    reexports += 1;
    for (const { from, to } of bindings(list)) exported.set(to, `${name}.${from}`);
    return `const ${name} = await __llmRequire(${JSON.stringify(resolveSpecifier(spec, key))});`;
  });
  body = body.replace(STATIC_IMPORT, (_whole, list, _quote, spec) => {
    const names = bindings(list);
    const binding = names.map(({ from, to }) => (from === to ? from : `${from}: ${to}`)).join(", ");
    return `const { ${binding} } = await __llmRequire(${JSON.stringify(resolveSpecifier(spec, key))});`;
  });
  body = body.replace(BARE_IMPORT, (_whole, _quote, spec) => `await __llmRequire(${JSON.stringify(resolveSpecifier(spec, key))});`);
  body = body.replace(EXPORT_LIST, (_whole, list) => {
    for (const { from, to } of bindings(list)) exported.set(to, from);
    return "";
  });
  body = body.replace(EXPORT_DECL, (_whole, kind, name) => {
    exported.set(name, name);
    return `${kind} ${name}`;
  });
  body = body.replace(DYNAMIC_IMPORT, (_whole, _quote, spec) => `__llmRequire(${JSON.stringify(resolveSpecifier(spec, key))})`);
  body = body.replace(META_URL, "__llmUrl");

  for (const [pattern, what] of [
    [/^[ \t]*export\s+\*/m, "export * from"],
    [/^[ \t]*export\s+\{[^}]*\}\s*from/m, "export { … } from"],
    [/^[ \t]*export\s/m, "export"],
    [/^[ \t]*import\s/m, "import"],
  ]) {
    if (pattern.test(body)) throw new Error(`${key}: a ${what} statement survived the build; scripts/build.mjs must learn it`);
  }

  const names = [...exported.entries()].map(([to, from]) => (to === from ? to : `${to}: ${from}`));
  const all = [...stars.map((name) => `...${name}`), ...names];
  if (all.length) body += `\n__llmExport({ ${all.join(", ")} });\n`;
  return body;
}

/** Every module reached from `entry`, dependencies first, as [key, body]. */
export function bundle(entry = "src/ui/app.js", root = ROOT) {
  const order = [];
  const seen = new Set();
  const visit = (key) => {
    if (seen.has(key)) return;
    seen.add(key);
    const source = readFileSync(join(root, key), "utf8");
    const deps = [];
    for (const pattern of [STATIC_IMPORT, BARE_IMPORT, EXPORT_STAR, EXPORT_REEXPORT]) {
      pattern.lastIndex = 0;
      for (const match of source.matchAll(pattern)) deps.push(resolveSpecifier(match[match.length - 1], key));
    }
    DYNAMIC_IMPORT.lastIndex = 0;
    for (const match of source.matchAll(DYNAMIC_IMPORT)) deps.push(resolveSpecifier(match[2], key));
    for (const dep of deps) visit(dep);
    order.push([key, transformModule(source, key)]);
  };
  visit(entry);
  return order;
}

/** The registry every module runs in. Written out here so the built page can be read. */
export const RUNTIME = `(() => {
  const factories = new Map();
  const loaded = new Map();
  const urlOf = (key) => ${JSON.stringify(BUNDLE_ORIGIN)} + "/" + key;
  const define = (key, body) => factories.set(key, body);
  const require = (key) => {
    if (!loaded.has(key)) {
      const factory = factories.get(key);
      if (!factory) return Promise.reject(new Error("not in this build: " + key));
      loaded.set(key, Promise.resolve().then(async () => {
        const exported = {};
        await factory(exported, require, urlOf(key), (more) => Object.assign(exported, more));
        return exported;
      }));
    }
    return loaded.get(key);
  };
  globalThis.__llmRequire = require;
  globalThis.__llmDefine = define;
})();
`;

/**
 * The page's favicon: the mark at 16 and 32 px, inlined as data: URLs. A `<link rel="icon">`
 * pointing at a file beside the page would be one more request for the network contract to
 * explain, and the policy already permits data: images, so the mark travels inside the file
 * that names it. Both sizes are the small drawing, which is the one that survives a tab.
 */
function faviconLinks() {
  return [16, 32]
    .map(
      (size) =>
        `<link rel="icon" type="image/png" sizes="${size}x${size}" href="data:image/png;base64,${icon(size).toString("base64")}" />`,
    )
    .join("\n    ");
}

const sha256 = (text) => `sha256-${createHash("sha256").update(text, "utf8").digest("base64")}`;

const safeJson = (value) => JSON.stringify(value).replace(/<\/script/gi, "<\\/script");

const SKILL_FRONT_MATTER = /^---\r?\n([\s\S]*?)\r?\n---\r?\n?([\s\S]*)$/;

function parseSkillFile(text, fallbackName) {
  const match = SKILL_FRONT_MATTER.exec(text);
  if (!match) return { name: fallbackName, description: "", hosts: [], version: null, keywords: [], triggers: [], body: text.trim() };
  const meta = {};
  for (const line of match[1].split(/\r?\n/)) {
    const kv = /^([a-zA-Z_-]+)\s*:\s*(.*)$/.exec(line.trim());
    if (!kv) continue;
    let value = kv[2].trim().replace(/^["']|["']$/g, "");
    if (value.startsWith("[") && value.endsWith("]")) {
      value = value.slice(1, -1).split(",").map((s) => s.trim().replace(/^["']|["']$/g, "")).filter(Boolean);
    }
    meta[kv[1]] = value;
  }
  const body = match[2].trim();
  const triggers = [];
  const seenTriggers = new Set();
  const pushTrigger = (t) => {
    const clean = t.replace(/\s+/g, " ").trim();
    if (!clean || seenTriggers.has(clean.toLowerCase())) return;
    seenTriggers.add(clean.toLowerCase());
    triggers.push(clean);
  };
  // Quoted phrases in a "Use this when …" paragraph (skillsRouter.triggersOf format).
  const usePara = /Use (?:this|it) when([\s\S]*?)(?:\n\s*\n|$)/.exec(body)?.[1] ?? "";
  for (const m of usePara.matchAll(/["“]([^"”]{3,80})["”]/g)) pushTrigger(m[1]);
  // Bullet items under a "## When to use" heading.
  const section = /^##\s+When to use\b[^\n]*\n([\s\S]*?)(?=\r?\n##\s|(?![\s\S]))/im.exec(body);
  if (section) {
    for (const line of section[1].split(/\r?\n/)) {
      const bullet = /^\s*[-*]\s+(.+)$/.exec(line);
      if (bullet) pushTrigger(bullet[1]);
    }
  }
  return {
    name: meta.name || fallbackName,
    description: meta.description || "",
    hosts: Array.isArray(meta.hosts) ? meta.hosts : meta.hosts ? [meta.hosts] : [],
    version: meta.version == null ? null : /^\d+$/.test(String(meta.version)) ? Number(meta.version) : meta.version,
    keywords: Array.isArray(meta.keywords) ? meta.keywords : meta.keywords ? [meta.keywords] : [],
    triggers,
    body,
  };
}

/** Inline all SKILL.md packs from skills/ into the bundle so the pane needs no server. */
export function inlineSkills(dir = join(ROOT, "skills")) {
  if (!existsSync(dir)) return [];
  const out = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    if (!entry.isDirectory()) continue;
    const file = join(dir, entry.name, "SKILL.md");
    if (!existsSync(file)) continue;
    out.push(parseSkillFile(readFileSync(file, "utf8"), entry.name));
  }
  return out.sort((a, b) => a.name.localeCompare(b.name));
}

/** Inline static JSON assets (the Office.js reference index) keyed by repo path. */
export function inlineAssets(root = ROOT) {
  const out = {};
  const apiRef = join(root, "references/officejs.json");
  if (existsSync(apiRef)) out["references/officejs.json"] = readFileSync(apiRef, "utf8");
  return out;
}

// ─────────────────────────────────────────────────────────────────────── the page

/** The whole page: template, stylesheet, one script, and the policy that pins the script. */
export function buildPage({ template, css, pagesUrl, origins = null }) {
  const order = bundle();
  const skills = inlineSkills();
  const assets = inlineAssets();
  const script = [
    "// llm-office, built. One file: this script is the whole pane.",
    `globalThis.__LLM_OFFICE_PAGES__ = ${safeJson(pagesUrl)};`,
    `globalThis.__LLM_OFFICE_SKILLS__ = ${safeJson(skills)};`,
    `globalThis.__LLM_OFFICE_ASSETS__ = ${safeJson(assets)};`,
    RUNTIME,
    ...order.map(([key, body]) => `__llmDefine(${JSON.stringify(key)}, async (__llmExports, __llmRequire, __llmUrl, __llmExport) => {\n${body}\n});`),
    `__llmRequire(${JSON.stringify("src/ui/app.js")}).catch((error) => console.error("[llm-office] the pane did not start:", error));`,
  ].join("\n");

  let html = template;
  const must = (marker, replacement) => {
    if (!html.includes(marker)) throw new Error(`src/ui/taskpane.html has changed: ${marker} is not there`);
    html = html.replace(marker, () => replacement);
  };

  // The policy goes in first, before anything that could make a request, and the
  // contract comment right after it so anyone who opens the file reads it before the code.
  must(
    "<!-- BUILD:META -->",
    `${headMeta({ scriptHash: sha256(script), origins })}\n    ${contractComment({ pagesUrl })}`,
  );
  must("<!-- BUILD:FAVICON -->", faviconLinks());
  must("<!-- BUILD:STYLE -->", `<style>\n${css}\n    </style>`);
  must("<!-- BUILD:OFFICEJS -->", `<script src="${OFFICE_JS}"></script>`);
  must("<!-- BUILD:SCRIPT -->", `<script type="module">${script}</script>`);
  return { html, script, modules: order.map(([key]) => key) };
}

/** Ultra-strict CSP for the public landing page: zero external scripts, zero outbound network. */
export function landingPolicy({ scriptHash }) {
  return [
    "default-src 'none'",
    `script-src '${scriptHash}'`,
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
  ].join("; ");
}

/** Build the self-contained GitHub Pages landing page (dist/index.html). */
export function buildLandingPage({ template, css, logoSvg, smallLogoSvg = LOGO_MARK_SVG }) {
  const inlineLogo = logoSvg.replace(/\s+xmlns="[^"]*"/g, "");
  const policy = landingPolicy({ scriptHash: sha256(LANDING_DETECT_SCRIPT) });
  let html = template;
  const must = (marker, replacement) => {
    if (!html.includes(marker)) throw new Error(`src/ui/landing.html has changed: ${marker} is not there`);
    html = html.replace(marker, () => replacement);
  };
  must(
    "<!-- BUILD:META -->",
    `<meta http-equiv="Content-Security-Policy" content="${policy}" />\n    <meta name="referrer" content="no-referrer" />`,
  );
  must("<!-- BUILD:FAVICON -->", faviconLinks());
  must("<!-- BUILD:STYLE -->", `<style>\n${css}\n    </style>`);
  must("<!-- BUILD:LOGO_SMALL -->", smallLogoSvg);
  must("<!-- BUILD:LOGO -->", inlineLogo);
  must("<!-- BUILD:DETECT -->", `<script>${LANDING_DETECT_SCRIPT}</script>`);
  return { html, script: LANDING_DETECT_SCRIPT, policy };
}

// ─────────────────────────────────────────────────────────────────── the manifest

/**
 * The manifest: the source with __PAGES_URL__ filled in, and one note saying with what.
 * test/bundle.test.mjs and scripts/sideload.mjs read the same template through the same
 * renderer, so dist/ and a sideloaded copy cannot disagree about the address.
 */
export function buildManifest(source, { pagesUrl, placeholderNote, sourceName = "manifests/manifest.xml" }) {
  const filled = renderManifest({ pagesUrl, source });
  const note = [
    `<!-- Generated by scripts/build.mjs from ${sourceName}. Do not edit: change the source and rebuild.`,
    `     Pages URL: ${pagesUrl}`,
    // No double hyphen anywhere in here: XML forbids it inside a comment, and this comment is
    // inside the manifest Office parses. So the flag is described rather than written.
    placeholderNote ? "     PLACEHOLDER: run the build again with your Pages URL as its pages argument." : "",
    "-->",
  ]
    .filter(Boolean)
    .join("\n");
  if (!filled.includes("<!-- PLACEHOLDER -->")) throw new Error("a manifest lost its <!-- PLACEHOLDER --> marker");
  return filled.replace("<!-- PLACEHOLDER -->", note);
}

// ────────────────────────────────────────────────────────────────────── the build

/**
 * @param {object} [o]
 * @param {string} [o.pagesUrl]   where the bundle will be served from; https, ending in /
 * @param {string[]|null} [o.origins]  pin connect-src to these origins
 * @param {string} [o.outDir]
 */
export function build({ pagesUrl = null, origins = null, outDir = join(ROOT, "dist") } = {}) {
  const pinned = origins ?? null;
  const explicit = Boolean(pagesUrl);
  const url = normalisePagesUrl(pagesUrl ?? DEFAULT_PAGES_URL);

  const template = readFileSync(join(ROOT, "src/ui/taskpane.html"), "utf8");
  const css = readFileSync(join(ROOT, "src/ui/app.css"), "utf8");
  const { html, script, modules } = buildPage({ template, css, pagesUrl: url, origins: pinned });

  const landingTemplate = readFileSync(join(ROOT, "src/ui/landing.html"), "utf8");
  const landingCss = readFileSync(join(ROOT, "src/ui/landing.css"), "utf8");
  const logoSvg = readFileSync(join(ROOT, "assets/logo.svg"), "utf8");
  const landingBuilt = buildLandingPage({ template: landingTemplate, css: landingCss, logoSvg });

  rmSync(outDir, { recursive: true, force: true });
  mkdirSync(outDir, { recursive: true });
  writeFileSync(join(outDir, LANDING_PAGE), landingBuilt.html, "utf8");
  writeFileSync(join(outDir, PAGE), html, "utf8");
  for (const size of ICON_SIZES) writeFileSync(join(outDir, `icon-${size}.png`), icon(size));
  // network-contract.txt is the flat list of destinations. It is generated without the Pages
  // URL and without the policy's sources on purpose: an address only belongs in the contract
  // when the page can actually reach it, and those two are where the file was fetched from and
  // what the policy permits. Both are described there in words instead.
  writeFileSync(join(outDir, "network-contract.txt"), `${contractText()}\n`, "utf8");

  const xml = buildManifest(manifestSource(ROOT), { pagesUrl: url, placeholderNote: !explicit, sourceName: "manifests/manifest.xml" });
  writeFileSync(join(outDir, MANIFEST_FILE), xml, "utf8");
  const outlookXml = buildManifest(outlookManifestSource(ROOT), { pagesUrl: url, placeholderNote: !explicit, sourceName: "manifests/manifest-outlook.xml" });
  writeFileSync(join(outDir, OUTLOOK_MANIFEST_FILE), outlookXml, "utf8");
  const manifests = [MANIFEST_FILE, OUTLOOK_MANIFEST_FILE];

  return {
    outDir,
    page: join(outDir, PAGE),
    landing: join(outDir, LANDING_PAGE),
    landingRaw: Buffer.byteLength(landingBuilt.html),
    raw: Buffer.byteLength(html),
    gzip: gzipSync(Buffer.from(html), { level: 9 }).length,
    modules,
    manifests,
    pagesUrl: url,
    origins: pinned,
    scriptBytes: Buffer.byteLength(script),
  };
}

/** Build into a temporary directory and compare it with `committed` (defaults to dist/), file by file. */
export function check(committed = join(ROOT, "dist")) {
  const scratch = join(tmpdir(), `llm-office-build-${process.pid}`);
  const fresh = build({ outDir: scratch });
  const differences = [];
  const files = readdirSync(scratch).sort();
  for (const file of files) {
    const a = readFileSync(join(scratch, file));
    const bPath = join(committed, file);
    if (!existsSync(bPath)) differences.push(`${file}: missing from dist/`);
    else if (!a.equals(readFileSync(bPath))) differences.push(`${file}: dist/ differs from a fresh build`);
  }
  if (existsSync(committed)) {
    for (const file of readdirSync(committed)) if (!files.includes(file)) differences.push(`${file}: in dist/ but not built by this tree`);
  }
  rmSync(scratch, { recursive: true, force: true });
  if (differences.length) {
    console.error("dist/ is not what this tree builds:");
    for (const line of differences) console.error(`  ${line}`);
    return 1;
  }
  console.log(`dist/ matches a fresh build: ${files.length} files, ${(fresh.raw / 1024).toFixed(1)} kB page`);
  return 0;
}

const kb = (n) => `${(n / 1024).toFixed(1)} kB`;

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  const flag = (name) => {
    const at = args.indexOf(`--${name}`);
    return at >= 0 ? args[at + 1] : undefined;
  };
  if (args.includes("--check")) process.exit(check());
  const origins = args.flatMap((arg, index) => (arg === "--connect-origin" ? [args[index + 1]] : [])).filter(Boolean);
  const out = build({ pagesUrl: flag("pages") ?? null, origins: origins.length ? origins : null, outDir: flag("out") });
  console.log(`built ${relative(ROOT, out.outDir)}/`);
  console.log(`  ${LANDING_PAGE}  ${kb(out.landingRaw)} raw — public landing page (0 external requests)`);
  console.log(`  ${PAGE}  ${kb(out.raw)} raw, ${kb(out.gzip)} gzipped — ${out.modules.length} modules, one script`);
  for (const size of ICON_SIZES) console.log(`  icon-${size}.png`);
  for (const file of out.manifests) {
    console.log(`  ${file}  (${file === OUTLOOK_MANIFEST_FILE ? "Mailbox" : MANIFEST_HOSTS.join(", ")})`);
  }
  console.log(`  network-contract.txt`);
  console.log(`  pages    ${out.pagesUrl}${out.pagesUrl === DEFAULT_PAGES_URL ? " (PLACEHOLDER: pass --pages)" : ""}`);
  console.log(`  connect  ${out.origins ? out.origins.join(" ") : "https: + loopback over http"}`);
}
