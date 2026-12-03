// The page's Content-Security-Policy, as one line.
//
// A static page has one hard limit here and it is worth stating plainly: the policy is
// written into the file at build time, and the model server's address is chosen at run
// time. A `connect-src` cannot name an address that is typed in tomorrow. So:
//
//   · by default `connect-src` is scheme-scoped — any https origin, plus loopback over
//     http, which is what Ollama, LM Studio, llama.cpp and vLLM look like on a laptop.
//     Everything else in the policy is as tight as it can be: no inline script by
//     keyword (one sha256 hash), no eval, no frames, no workers, no forms, no objects,
//     no fonts or images from anywhere but the file itself;
//   · `--connect-origin` builds the same page pinned to one origin (a company proxy, a
//     self-hosted vLLM), and then `connect-src` is exactly that origin.
//
// The origin actually used is enforced twice at run time, by core/guard.js and by
// core/client.js, because the policy above cannot do it on its own. That is documented
// in the README under "What can and cannot be enforced".

/** Microsoft's Office.js: the one script in the page that we did not write. */
export const OFFICE_JS_ORIGIN = "https://appsforoffice.microsoft.com";
export const OFFICE_JS = `${OFFICE_JS_ORIGIN}/lib/1.1/hosted/office.js`;

/** Loopback over plain http: allowed neither by CSP default nor by mixed-content rules. */
export const LOOPBACK_SOURCES = ["http://localhost:*", "http://127.0.0.1:*"];

/** The connect-src list for a build: one origin when pinned, otherwise the scheme. */
export function connectSources({ origins = null } = {}) {
  const pinned = (origins ?? []).map((origin) => String(origin).trim()).filter(Boolean);
  if (pinned.length) return pinned;
  return ["https:", ...LOOPBACK_SOURCES];
}

/**
 * @param {object} o
 * @param {string} o.scriptHash  base64 sha256 of the page's one inline script
 * @param {string[]|null} [o.origins]  pin connect-src to these origins
 */
export function contentSecurityPolicy({ scriptHash, origins = null } = {}) {
  const digest = String(scriptHash ?? "").replace(/^sha256-/, "");
  if (!/^[A-Za-z0-9+/]+={0,2}$/.test(digest) || digest.length < 40) {
    throw new Error(`contentSecurityPolicy needs the script's sha256 in base64, not ${JSON.stringify(scriptHash)}`);
  }
  return [
    "default-src 'none'",
    // One inline script, by the hash of its bytes, plus Office.js by origin. Never
    // 'unsafe-inline', never 'unsafe-eval', never 'strict-dynamic'.
    `script-src 'sha256-${digest}' ${OFFICE_JS_ORIGIN}`,
    // The stylesheet is in the file. A style cannot reach the network on its own: its
    // url() loads are governed by img-src and font-src, and both are data: only.
    "style-src 'unsafe-inline'",
    "img-src data:",
    "font-src data:",
    `connect-src ${connectSources({ origins }).join(" ")}`,
    "frame-src 'none'",
    "child-src 'none'",
    "worker-src 'none'",
    "media-src 'none'",
    "manifest-src 'none'",
    "object-src 'none'",
    "form-action 'none'",
    "base-uri 'none'",
  ].join("; ");
}

/** The `<meta>` elements that carry the policy and the two leak-plugging statements. */
export function headMeta({ scriptHash, origins = null }) {
  return [
    `<meta http-equiv="Content-Security-Policy" content="${contentSecurityPolicy({ scriptHash, origins })}" />`,
    // No referrer: the model server is told nothing about where the pane was opened from.
    '<meta name="referrer" content="no-referrer" />',
    // No name is resolved ahead of the request that needs it.
    '<meta http-equiv="X-DNS-Prefetch-Control" content="off" />',
  ].join("\n  ");
}
