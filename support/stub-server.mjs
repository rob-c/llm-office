// A stub OpenAI-compatible server, for tests only. It lives in support/, not in test/,
// so the test runner does not try to run it as a test.
//
// It records every request it receives — method, path, headers, parsed body — and answers
// GET /v1/models and POST /v1/chat/completions the way a real server does, including SSE.
// Everything about the shipped add-in is tested against this, on 127.0.0.1, with no
// network access at all.

import { createServer } from "node:http";
import { createServer as createHttpsServer } from "node:https";

/** One SSE frame, exactly as a server writes it. */
export const frame = (chunk) => `data: ${JSON.stringify(chunk)}\n\n`;

export const DONE = "data: [DONE]\n\n";

/** A content delta, the shape every OpenAI-compatible server sends. */
export const textChunk = (content, extra = {}) => frame({ object: "chat.completion.chunk", choices: [{ index: 0, delta: { content }, ...extra }] });

/** A tool-call delta: the first carries id and name, the rest carry fragments of arguments. */
export const toolChunk = (index, { id, name, args } = {}) =>
  frame({
    object: "chat.completion.chunk",
    choices: [
      {
        index: 0,
        delta: { tool_calls: [{ index, ...(id ? { id } : {}), type: "function", function: { ...(name ? { name } : {}), ...(args !== undefined ? { arguments: args } : {}) } }] },
      },
    ],
  });

/** The default answer: echo what was asked, one word at a time. */
function defaultFrames(payload) {
  const last = [...(payload.messages ?? [])].reverse().find((message) => message.role === "user");
  const words = `stub says: ${last?.content ?? ""}`.split(" ");
  return [
    ...words.map((word, index) => textChunk(index ? ` ${word}` : word)),
    textChunk("", { finish_reason: "stop" }),
    DONE,
  ];
}

/**
 * @param {object} [o]
 * @param {string[]} [o.models]     what GET /v1/models lists
 * @param {Function} [o.chat]       (payload, requestNumber) → {frames} | {json} | {status, body}
 * @param {string} [o.requireKey]   answer 401 unless the bearer token is this one
 */
export async function startStub({ models = ["stub-small", "stub-large"], chat = null, requireKey = null, tls = null } = {}) {
  const requests = [];

  const handler = (req, res) => {
    let raw = "";
    req.on("data", (chunk) => {
      raw += chunk;
    });
    req.on("end", () => {
      const url = new URL(req.url, "http://stub.invalid");
      let body = null;
      try {
        body = raw ? JSON.parse(raw) : null;
      } catch {
        body = raw;
      }
      requests.push({ method: req.method, path: url.pathname, headers: req.headers, body });
      res.setHeader("access-control-allow-origin", "*");

      if (req.method === "OPTIONS") {
        res.setHeader("access-control-allow-headers", "authorization, content-type, x-api-key");
        res.setHeader("access-control-allow-methods", "GET, POST, OPTIONS");
        res.end();
        return;
      }

      if (requireKey && req.headers.authorization !== `Bearer ${requireKey}`) {
        res.statusCode = 401;
        res.setHeader("content-type", "application/json");
        res.end(JSON.stringify({ error: { message: "invalid api key" } }));
        return;
      }

      if (req.method === "GET" && url.pathname === "/v1/models") {
        if (typeof models === "function") {
          const script = models(requests.length);
          res.statusCode = script.status ?? 200;
          res.setHeader("content-type", "application/json");
          for (const [k, v] of Object.entries(script.headers ?? {})) res.setHeader(k, v);
          res.end(JSON.stringify(script.body ?? { object: "list", data: [] }));
          return;
        }
        res.setHeader("content-type", "application/json");
        res.end(JSON.stringify({ object: "list", data: models.map((id) => ({ id, object: "model", owned_by: "stub" })) }));
        return;
      }

      if (req.method === "POST" && url.pathname === "/v1/chat/completions") {
        const script = chat ? chat(body, requests.length) : { frames: defaultFrames(body ?? {}) };
        if (script.status) {
          res.statusCode = script.status;
          res.setHeader("content-type", "application/json");
          for (const [k, v] of Object.entries(script.headers ?? {})) res.setHeader(k, v);
          res.end(JSON.stringify(script.body ?? { error: { message: "refused" } }));
          return;
        }
        if (script.json) {
          res.setHeader("content-type", "application/json");
          res.end(JSON.stringify(script.json));
          return;
        }
        res.setHeader("content-type", "text/event-stream");
        if (typeof script.stream === "function") {
          script.stream(res);
          return;
        }
        for (const piece of script.frames) res.write(piece);
        res.end();
        return;
      }

      res.statusCode = 404;
      res.end("not found");
    });
    req.on("error", () => res.end());
  };
  const server = tls ? createHttpsServer(tls, handler) : createServer(handler);

  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  const { port } = server.address();
  const scheme = tls ? "https" : "http";

  return {
    url: `${scheme}://127.0.0.1:${port}/v1`,
    origin: `${scheme}://127.0.0.1:${port}`,
    port,
    requests,
    close: () => new Promise((resolve) => server.close(resolve)),
  };
}

// ───────────────────────────────── two more servers the pane's own tests need

/**
 * A server that answers whatever is asked with one status, so every error the pane can show
 * can be produced on purpose: 401 with a refused key, 404 for the wrong path, and so on.
 */
export async function startStatusServer(status, { body = { error: { message: `status ${status}` } }, headers = {} } = {}) {
  const requests = [];
  const server = createServer((req, res) => {
    requests.push({ method: req.method, url: req.url });
    req.on("data", () => {});
    res.setHeader("access-control-allow-origin", "*");
    for (const [name, value] of Object.entries(headers)) res.setHeader(name, value);
    res.statusCode = status;
    res.setHeader("content-type", typeof body === "string" ? "text/plain" : "application/json");
    res.end(typeof body === "string" ? body : JSON.stringify(body));
  });
  await new Promise((done) => server.listen(0, "127.0.0.1", done));
  const { port } = server.address();
  return {
    origin: `http://127.0.0.1:${port}`,
    url: `http://127.0.0.1:${port}/v1`,
    requests,
    close: () => new Promise((done) => server.close(done)),
  };
}

/** A server that answers the model list and then holds a chat request open until released. */
export async function startHeldChat() {
  const release = [];
  const requests = [];
  const server = createServer((req, res) => {
    requests.push({ method: req.method, url: req.url });
    res.setHeader("access-control-allow-origin", "*");
    req.on("data", () => {});
    req.on("end", () => {
      if (req.method === "GET") {
        res.setHeader("content-type", "application/json");
        res.end(JSON.stringify({ data: [{ id: "held-model" }] }));
        return;
      }
      res.writeHead(200, { "content-type": "text/event-stream" });
      res.write(`data: ${JSON.stringify({ choices: [{ index: 0, delta: { content: "half an answer" } }] })}\n\n`);
      release.push(() => {
        res.write("data: [DONE]\n\n");
        res.end();
      });
    });
  });
  await new Promise((done) => server.listen(0, "127.0.0.1", done));
  const { port } = server.address();
  return {
    origin: `http://127.0.0.1:${port}`,
    url: `http://127.0.0.1:${port}/v1`,
    requests,
    release: () => release.forEach((done) => done()),
    close: () => new Promise((done) => server.closeAllConnections?.() ?? server.close(done)),
  };
}
