// The network contract, in English, written once and used three times: as the panel the
// pane shows, as the comment at the top of the built file, and as dist/network-contract.txt.
// One text, three readers, no chance of the three disagreeing.
//
// Every sentence here is either backed by a test in test/ or worded as a limit. There is
// no "no data leaves": what leaves is written out, and what the page cannot control is
// written out beside it.

import { LOOPBACK_SOURCES, OFFICE_JS, OFFICE_JS_ORIGIN } from "./csp.js";

/** The inert origin the bundled modules are named under inside the one script. */
export const BUNDLE_ORIGIN = "https://bundle.invalid";

/**
 * Every absolute address the built page contains, and why. test/bundle.test.mjs walks the
 * built file for URLs and fails on any that this list and the contract text do not name,
 * so a CDN, a font or a tracking pixel cannot arrive without somebody writing down why.
 *
 * The claim runs in both directions: nothing may be listed that the page does not really
 * contain, because the words of this list are bundled into the page with the rest of the
 * module. An entry kept for a thing that was never built would put its own address there.
 * (There was one: an SVG namespace for inline icons. The pane's one inline SVG, its header
 * mark, carries no namespace attribute, so the entry was removed, and the contract file is
 * now tested against the page.)
 */
export const URL_INVENTORY = [
  { url: OFFICE_JS_ORIGIN, kind: "script", why: "Office.js, Microsoft's host runtime: loaded as a script and nothing else" },
  { url: OFFICE_JS, kind: "script", why: "the one external script source in the page" },
  { url: BUNDLE_ORIGIN, kind: "inert", why: "the placeholder origin the bundled modules are named under; never fetched" },
];

/** The reason the inventory gives for an address, or null. */
export function whyAddress(url) {
  const bare = String(url).replace(/\/+$/, "");
  const hit = URL_INVENTORY.find((entry) => entry.url === url || entry.url === bare);
  return hit ? `${hit.kind}: ${hit.why}` : null;
}

/**
 * The contract, paragraph by paragraph.
 * @param {{officeJs?: string}} [o]
 */
export function contractParagraphs({ officeJs = OFFICE_JS } = {}) {
  return [
    {
      id: "loads",
      title: "What the page loads when it opens",
      body:
        "This page, from the host you opened it from, and Microsoft's Office.js from " +
        `${officeJs}. Office will not run an add-in without its own runtime, and it is the only software in ` +
        "this pane that was not built here. Office.js loads further files of its own from that same Microsoft " +
        "origin as it starts; those are the only requests in this page that are not yours. It can change " +
        "without notice and it runs with the same access as the rest of the page.",
    },
    {
      id: "destinations",
      title: "Every network destination, and when it is contacted",
      body:
        "Three, and no fourth. (1) The host this file was served from: the page itself, its icons and the " +
        "manifest, fetched by Office when the add-in is loaded and whenever the pane is opened. (2) " +
        `Microsoft's Office.js, from ${OFFICE_JS_ORIGIN}, plus the few files it fetches from that same origin ` +
        "while it initialises: loaded every time the pane opens, before any code here runs, because Office " +
        "will not run an add-in without its runtime. (3) The base URL in your settings, and only that: " +
        "GET {base}/models when you list models, POST {base}/chat/completions when you send a turn. There " +
        "is no fourth destination: no telemetry, analytics, error reporting, update check, font, image, " +
        "CDN, GitHub API or address of ours, because this project has no server to call.",
    },
    {
      id: "contacts",
      title: "What the page contacts after that",
      body:
        "The base URL you typed into Settings, and only that: a GET of {base}/models to list what the server " +
        "offers, and a POST to {base}/chat/completions for each turn. No telemetry, no analytics, no error " +
        "reporting, no update check, no fonts, no images and no CDN. The guard in this page refuses any other " +
        "origin before the request exists, and a test proves it does.",
    },
    {
      id: "sends",
      title: "What it sends there",
      body:
        "The messages you type, the conversation so far, the model id, the tools you allowed, and your " +
        "credential as a request header. If you leave the document tools on, it sends a short outline " +
        "snapshot of the open file, whatever ranges, paragraphs, or slides the assistant reads via " +
        "tools, and — when vision is enabled in Excel or PowerPoint — rendered PNG images of a " +
        "requested range or slide (which can show visible comments, charts, or watermarks) plus any " +
        "image you paste or attach. Images travel only inside the chat request to your configured " +
        "model server. It does not send the raw file, its path, your name, or anything about the " +
        "machine you are on.",
    },
    {
      id: "credentials",
      title: "Where your credential lives",
      body:
        "In this browser's local storage on this machine, under one key, in plain text, until you clear it. " +
        "It is not in the page's address, not in a cookie, not in the repository, and not sent anywhere but " +
        "the base URL you configured. Anyone who can run code in this browser profile, or read its files, " +
        "can read it: local storage is not a keychain.",
    },
    {
      id: "refused",
      title: "What is refused, and how",
      body:
        "fetch, XMLHttpRequest, WebSocket, EventSource, navigator.sendBeacon and RTCPeerConnection all pass " +
        "through a guard that compares the origin with the one in your settings. A redirect from the " +
        "configured origin is refused too, so a 302 cannot carry your conversation to a second address. The " +
        "Content-Security-Policy in this file is the second fence; it permits only this file's own script, " +
        "Office.js, and connections to https origins plus loopback over http.",
    },
    {
      id: "limits",
      title: "What this page cannot control",
      body:
        "Whoever hosts this file sees the request for the file itself, and your IP address, as any web server " +
        "does, and so does a CDN in front of it. Office talks to Microsoft as it always does, whatever an " +
        "add-in does. What the model server does with what you send is the server operator's business. And " +
        "whoever can change this file can change this contract: the policy is part of the file, which is why " +
        "the script's hash is in the policy and why the build can be rebuilt from the repository and compared.",
    },
    {
      id: "check",
      title: "How to check it yourself",
      body:
        "Open the pane's Network panel: it lists the origins contacted this session and every refusal, from " +
        "the guard's own memory. In the repository, npm test rebuilds the bundle and compares it with the " +
        "committed one, lists every absolute address in it with the reason it is there, and runs the guard " +
        "against a stub server on 127.0.0.1.",
    },
    {
      id: "unverified",
      title: "What has not been verified here, and needs a real Office host",
      body:
        "This bundle was checked in Node against a stub server on 127.0.0.1, and in a plain Chromium page " +
        "outside Office. Not verified, because each of these needs Excel, Word or PowerPoint: that a manifest " +
        "is accepted by its host and its button opens the pane; that the common selection API behaves the " +
        "same in all three, on the desktop and on the web; what the webviews do with mixed content, where " +
        "plain http to localhost is expected to work and to a LAN address is expected to be blocked, and " +
        "the WebKit webview on macOS is stricter than Chromium; and whether local storage persists there, " +
        "since a webview can partition or clear it, and the pane then keeps your settings for that session " +
        "only. The README section of the same name has the whole list.",
    },
  ];
}

/**
 * The contract as plain text, for dist/network-contract.txt.
 *
 * Only destinations appear here as addresses. The host this bundle is served from and the
 * policy's permitted sources are described rather than written out: this file is the list of
 * places the page can reach, and a host it was fetched from or a `connect-src` keyword is not
 * one of them. The manifest beside it carries the one Pages address the build fills in.
 * @param {{officeJs?: string}} [o]
 */
export function contractText({ officeJs = OFFICE_JS } = {}) {
  const lines = [
    "llm-office — the network contract",
    "=================================",
    "",
    "What this bundle contacts, in plain English. Generated from src/core/contract.js by",
    "scripts/build.mjs: the pane's Network panel shows these same sentences.",
    "",
  ];
  for (const part of contractParagraphs({ officeJs })) lines.push(part.title.toUpperCase(), "", part.body, "");
  lines.push(
    "EVERY ABSOLUTE ADDRESS IN THE BUILT PAGE",
    "",
    ...URL_INVENTORY.map((entry) => `${entry.url}\n    ${entry.kind}: ${entry.why}`),
    "",
    "Those three are the destinations. Two further things look like addresses and are not:",
    "",
    "  served-from",
    "    this page, the icons and the manifest beside it, fetched from whatever host serves this",
    "    bundle. Its address is the Pages URL the build fills in: it is in the manifest next to",
    "    this file and in the pane's copy of this contract, as __LLM_OFFICE_PAGES__.",
    `  policy: plain http on ${LOOPBACK_SOURCES.map((source) => source.replace(/^http:\/\//, "")).join(", ")}`,
    "    these are permitted sources in the policy's connect-src, not requests. The policy allows",
    "    https origins and plain http on the loopback interface, so a server on this laptop can be",
    "    reached; the guard, not the policy, is what limits the pane to one origin.",
    "",
    "The manifest references one placeholder, __PAGES_URL__, and nothing outside the folder it is",
    "replaced with. Office.js appears in the page, not in a manifest.",
    "",
  );
  return lines.join("\n");
}

/** The same contract, short, as the comment at the top of the built HTML file. */
export function contractComment({ officeJs = OFFICE_JS, pagesUrl = "" } = {}) {
  const rule = "=".repeat(78);
  return [
    "<!--",
    rule,
    " llm-office — one static page served from a web host. Read this before you type a key.",
    rule,
    "",
    " It loads: this page, and Microsoft's Office.js from",
    `   ${officeJs}`,
    "",
    " It contacts, after loading: the base URL you enter in Settings, and nothing else —",
    "   GET  {base}/models",
    "   POST {base}/chat/completions",
    "",
    " Your credential is stored in this browser's local storage and sent as a header to that",
    " one origin. It is not in this file, not in a URL, and not sent anywhere else.",
    "",
    " The full text is in the pane's Network panel and in network-contract.txt beside this",
    " file.",
    ...(pagesUrl ? ["", ` Served from: ${pagesUrl}`] : []),
    rule,
    "-->",
  ].join("\n");
}
