// The client: GET {base}/models and POST {base}/chat/completions, and nothing else.
//
// It is written against `fetch` alone, so the same code runs in the pane and here — which is
// what makes these tests statements about the shipped behaviour rather than about a copy. The
// two rules worth keeping: the only origin called is the one in the settings it was built
// with, and a credential appears in exactly one place, a header on a request to that origin.

import assert from "node:assert/strict";
import test from "node:test";
import {
  CHAT_PATH,
  LlmError,
  MODELS_PATH,
  UNREACHABLE,
  chatPayload,
  codeForStatus,
  createLlmClient,
  modelsFrom,
  readErrorBody,
  retryDelay,
} from "../src/core/client.js";

const settings = (over = {}) => ({ baseUrl: "https://llm.example/v1", model: "m", apiKey: "k", authKind: "bearer", ...over });

/** A fetch that records the URL and returns whatever it is told to. */
function fakeFetch(reply) {
  const calls = [];
  const impl = async (url, init = {}) => {
    calls.push({ url: String(url), init });
    return typeof reply === "function" ? reply(String(url), init) : reply;
  };
  impl.calls = calls;
  return impl;
}

const json = (body, init = {}) => new Response(JSON.stringify(body), { status: 200, headers: { "content-type": "application/json" }, ...init });

// ─────────────────────────────────────────────────────── status → code

const CODES = [
  [401, "AUTH"],
  [403, "AUTH"],
  [404, "NOT_FOUND"],
  [429, "RATE_LIMIT"],
  [408, "TIMEOUT"],
  [504, "TIMEOUT"],
  [400, "BAD_REQUEST"],
  [413, "BAD_REQUEST"],
  [422, "BAD_REQUEST"],
  [500, "UPSTREAM"],
  [503, "UPSTREAM"],
  [0, "UPSTREAM"],
];
for (const [status, code] of CODES) {
  test(`status ${status} is reported as ${code}`, () => {
    assert.equal(codeForStatus(status), code);
  });
}

test("the two routes are the only ones the client knows", () => {
  assert.equal(MODELS_PATH, "models");
  assert.equal(CHAT_PATH, "chat/completions");
});

// ─────────────────────────────────────────────────────── what the server said

test("an OpenAI error object's message is used as it stands", async () => {
  assert.equal(await readErrorBody(json({ error: { message: "model not loaded" } })), "model not loaded");
});

test("an error given as a bare string is the message", async () => {
  assert.equal(await readErrorBody(json({ error: "quota exceeded" })), "quota exceeded");
});

test("Ollama-style detail is read, as a string or as JSON", async () => {
  assert.equal(await readErrorBody(json({ detail: "no such model" })), "no such model");
  assert.equal(await readErrorBody(json({ detail: { msg: "bad" } })), '{"msg":"bad"}');
});

test("a plain message field is read too", async () => {
  assert.equal(await readErrorBody(json({ message: "nope" })), "nope");
});

test("a body that is not JSON is squashed onto one line and kept short", async () => {
  const html = `<html>\n\n  <body>  502 Bad Gateway   </body>\n</html>`;
  assert.equal(await readErrorBody(new Response(html)), "<html> <body> 502 Bad Gateway </body> </html>");
});

test("a very long body is cut at 300 characters", async () => {
  const body = "x".repeat(5000);
  assert.equal((await readErrorBody(new Response(body))).length, 300);
});

test("a response whose body cannot be read is not an error in itself", async () => {
  const broken = { text: async () => { throw new Error("stream closed"); } };
  assert.equal(await readErrorBody(broken), "");
});

// ─────────────────────────────────────────────────────── the model list

test("the list is read from data, keeping the server's order", () => {
  const models = modelsFrom({ data: [{ id: "b" }, { id: "a" }] });
  assert.deepEqual(models.map((m) => m.id), ["b", "a"]);
});

test("a bare array of models is read as well", () => {
  assert.equal(modelsFrom([{ id: "solo" }])[0].id, "solo");
});

test("a model given as a string is its own id and name", () => {
  assert.deepEqual(modelsFrom({ data: ["llama3"] })[0], { id: "llama3", name: "llama3", ownedBy: "" });
});

test("a name that is missing falls back to the id", () => {
  assert.equal(modelsFrom({ data: [{ id: "m" }] })[0].name, "m");
});

test("the owner is kept when the server gives one", () => {
  assert.equal(modelsFrom({ data: [{ id: "m", owned_by: "acme" }] })[0].ownedBy, "acme");
});

test("a model with no id at all is dropped, because it cannot be chosen", () => {
  assert.deepEqual(modelsFrom({ data: [{ name: "nameless" }] }), []);
});

test("optional server vision metadata is parsed from /models without changing unknown models", () => {
  const parsed = modelsFrom({
    data: [
      { id: "m-bool", vision: true },
      { id: "m-cap", capabilities: ["tools", "vision"] },
      { id: "m-arch", architecture: { input_modalities: ["text", "image"] } },
      { id: "m-mod", modalities: ["text"] },
      { id: "m-plain" },
    ],
  });
  assert.equal(parsed[0].vision, true);
  assert.equal(parsed[1].vision, true);
  assert.equal(parsed[2].vision, true);
  assert.equal(parsed[3].vision, false);
  assert.equal("vision" in parsed[4], false);
});

test("nothing at all is an empty list, not a crash", () => {
  assert.deepEqual(modelsFrom(null), []);
  assert.deepEqual(modelsFrom({}), []);
  assert.deepEqual(modelsFrom([]), []);
});

// ─────────────────────────────────────────────────────── the chat body

test("a chat payload always asks for a stream, because that is what the pane reads", () => {
  assert.equal(chatPayload({ model: "m", messages: [] }).stream, true);
});

test("tools are offered with tool_choice auto only when there are any", () => {
  const withTools = chatPayload({ model: "m", messages: [], tools: [{ type: "function" }] });
  assert.deepEqual(withTools.tools, [{ type: "function" }]);
  assert.equal(withTools.tool_choice, "auto");
  const without = chatPayload({ model: "m", messages: [] });
  assert.equal("tools" in without, false);
  assert.equal("tool_choice" in without, false);
});

test("an empty tool list is not offered at all", () => {
  assert.equal("tools" in chatPayload({ model: "m", messages: [], tools: [] }), false);
});

test("temperature and max_tokens are only sent when they are numbers", () => {
  const full = chatPayload({ model: "m", messages: [], temperature: 0.2, maxTokens: 500 });
  assert.equal(full.temperature, 0.2);
  assert.equal(full.max_tokens, 500);
  const none = chatPayload({ model: "m", messages: [], temperature: null, maxTokens: "500" });
  assert.equal("temperature" in none, false);
  assert.equal("max_tokens" in none, false);
});

// ─────────────────────────────────────────────────────── backoff

test("the wait doubles from the base and stops at the cap, give or take the jitter", () => {
  for (const [attempt, expected] of [[1, 500], [2, 1000], [3, 2000], [4, 4000]]) {
    const delay = retryDelay(attempt);
    assert.ok(delay >= expected && delay < expected + 150, `attempt ${attempt} waited ${delay}`);
  }
  assert.ok(retryDelay(20) >= 8000 && retryDelay(20) < 8150);
});

test("a Retry-After in seconds is obeyed", () => {
  const delay = retryDelay(1, "2");
  assert.ok(delay >= 2000 && delay < 2150, `waited ${delay}`);
});

test("a Retry-After that is a date is obeyed", () => {
  const when = new Date(Date.now() + 3000).toUTCString();
  const delay = retryDelay(1, when);
  assert.ok(delay >= 2000 && delay < 3200, `waited ${delay}`);
});

test("a Retry-After nobody can read falls back to the backoff", () => {
  const delay = retryDelay(1, "soon");
  assert.ok(delay >= 500 && delay < 650);
});

test("the base and the cap are the caller's to set", () => {
  const delay = retryDelay(3, null, { baseMs: 10, maxMs: 25 });
  assert.ok(delay >= 25 && delay < 175);
});

// ─────────────────────────────────────────────────────── the origin fence

test("with no base URL the client refuses before making a request", async () => {
  const client = createLlmClient({ settings: { baseUrl: "", model: "m" }, fetchImpl: fakeFetch(json({ data: [] })) });
  await assert.rejects(() => client.listModels(), (err) => {
    assert.equal(err.code, "NOT_CONFIGURED");
    return true;
  });
});

test("a guard that does not allow the origin stops the request existing", async () => {
  const fetchImpl = fakeFetch(json({ data: [] }));
  const guard = { allows: () => false, fetch: fetchImpl };
  const client = createLlmClient({ settings: settings(), fetchImpl, guard });
  await assert.rejects(() => client.listModels(), (err) => {
    assert.equal(err.code, "BLOCKED");
    assert.match(err.message, /Refusing to call https:\/\/llm\.example/);
    return true;
  });
  assert.equal(fetchImpl.calls.length, 0);
});

test("the models request goes to the configured origin, with the credential, and no redirect is followed", async () => {
  const fetchImpl = fakeFetch(json({ data: [{ id: "m" }] }));
  const client = createLlmClient({ settings: settings(), fetchImpl });
  await client.listModels();
  const [call] = fetchImpl.calls;
  assert.equal(call.url, "https://llm.example/v1/models");
  assert.equal(call.init.method, "GET");
  assert.equal(call.init.headers.authorization, "Bearer k");
  assert.equal(call.init.redirect, "error");
});

test("a model list that does not come back is a described failure, not a stack trace", async () => {
  const failing = async () => {
    throw new TypeError("fetch failed");
  };
  const client = createLlmClient({ settings: settings(), fetchImpl: failing });
  await assert.rejects(() => client.listModels(), (err) => {
    assert.equal(err.code, "UNREACHABLE");
    assert.equal(err.message, UNREACHABLE);
    return true;
  });
});

test("a timeout is its own code, with the origin in the sentence", async () => {
  const failing = async () => {
    const error = new Error("The operation was aborted");
    error.name = "TimeoutError";
    throw error;
  };
  const client = createLlmClient({ settings: settings(), fetchImpl: failing });
  await assert.rejects(() => client.listModels(), (err) => {
    assert.equal(err.code, "TIMEOUT");
    assert.match(err.message, /No answer from https:\/\/llm\.example in time/);
    return true;
  });
});

test("a refusal from the guard inside fetch is reported as blocked, not as unreachable", async () => {
  const failing = async () => {
    throw new TypeError("refused by the llm-office network guard: https://other.example/");
  };
  const client = createLlmClient({ settings: settings(), fetchImpl: failing });
  await assert.rejects(() => client.listModels(), (err) => {
    assert.equal(err.code, "BLOCKED");
    return true;
  });
});

test("a refused key on the model list carries the status and the server's words", async () => {
  const client = createLlmClient({ settings: settings(), fetchImpl: fakeFetch(json({ error: { message: "bad key" } }, { status: 401 })) });
  await assert.rejects(() => client.listModels(), (err) => {
    assert.ok(err instanceof LlmError);
    assert.equal(err.status, 401);
    assert.equal(err.code, "AUTH");
    assert.equal(err.detail, "bad key");
    return true;
  });
});

test("a model list that is not JSON is a bad response rather than an empty list", async () => {
  const client = createLlmClient({ settings: settings(), fetchImpl: fakeFetch(new Response("<html>", { status: 200 })) });
  await assert.rejects(() => client.listModels(), (err) => {
    assert.equal(err.code, "BAD_RESPONSE");
    return true;
  });
});

// ─────────────────────────────────────────────────────── the chat request

test("a chat request is a POST of the payload, with the credential, to the chat route", async () => {
  const fetchImpl = fakeFetch(json({}, { status: 200 }));
  const client = createLlmClient({ settings: settings(), fetchImpl });
  await client.chat(chatPayload({ model: "m", messages: [{ role: "user", content: "hi" }] }));
  const [call] = fetchImpl.calls;
  assert.equal(call.url, "https://llm.example/v1/chat/completions");
  assert.equal(call.init.method, "POST");
  assert.equal(JSON.parse(call.init.body).model, "m");
  assert.equal(call.init.headers["content-type"], "application/json");
});

test("a successful response is handed back for the caller to stream", async () => {
  const body = new Response("data: {}\n\n", { status: 200 });
  const client = createLlmClient({ settings: settings(), fetchImpl: fakeFetch(body) });
  assert.equal(await client.chat({ model: "m", messages: [] }), body);
});

test("a retryable status is retried, and the retry is not charged to the caller", async () => {
  const waits = [];
  let attempt = 0;
  const fetchImpl = fakeFetch(() => {
    attempt += 1;
    return attempt === 1 ? json({ error: { message: "busy" } }, { status: 503 }) : json({}, { status: 200 });
  });
  const client = createLlmClient({ settings: settings(), fetchImpl, sleep: async (ms) => waits.push(ms) });
  const res = await client.chat({ model: "m", messages: [] });
  assert.equal(res.ok, true);
  assert.equal(fetchImpl.calls.length, 2);
  assert.equal(waits.length, 1);
});

test("a status asking again cannot fix is reported at once", async () => {
  const fetchImpl = fakeFetch(json({ error: { message: "bad key" } }, { status: 401 }));
  const client = createLlmClient({ settings: settings(), fetchImpl, sleep: async () => {} });
  await assert.rejects(() => client.chat({ model: "m", messages: [] }), (err) => {
    assert.equal(err.code, "AUTH");
    return true;
  });
  assert.equal(fetchImpl.calls.length, 1);
});

test("retries run out, and the last failure is what the caller sees", async () => {
  const fetchImpl = fakeFetch(json({ error: { message: "still busy" } }, { status: 503 }));
  const client = createLlmClient({ settings: settings(), fetchImpl, retries: 2, sleep: async () => {} });
  await assert.rejects(() => client.chat({ model: "m", messages: [] }), (err) => {
    assert.equal(err.status, 503);
    assert.equal(err.code, "UPSTREAM");
    return true;
  });
  assert.equal(fetchImpl.calls.length, 3);
});

test("retries are off when the caller asks for none", async () => {
  const fetchImpl = fakeFetch(json({}, { status: 503 }));
  const client = createLlmClient({ settings: settings(), fetchImpl, retries: 0, sleep: async () => {} });
  await assert.rejects(() => client.chat({ model: "m", messages: [] }));
  assert.equal(fetchImpl.calls.length, 1);
});

test("a Retry-After on a chat failure is used as the wait", async () => {
  const waits = [];
  let attempt = 0;
  const fetchImpl = fakeFetch(() => {
    attempt += 1;
    return attempt === 1
      ? json({ error: { message: "slow down" } }, { status: 429, headers: { "retry-after": "1", "content-type": "application/json" } })
      : json({}, { status: 200 });
  });
  const client = createLlmClient({ settings: settings(), fetchImpl, sleep: async (ms) => waits.push(ms) });
  await client.chat({ model: "m", messages: [] });
  assert.ok(waits[0] >= 1000 && waits[0] < 1200, `waited ${waits[0]}`);
});

test("a person pressing Stop is never retried, because they asked for it to end", async () => {
  const controller = new AbortController();
  controller.abort();
  let attempts = 0;
  const fetchImpl = fakeFetch(async () => {
    attempts += 1;
    throw new DOMException("Aborted", "AbortError");
  });
  const client = createLlmClient({ settings: settings(), fetchImpl, sleep: async () => {} });
  await assert.rejects(() => client.chat({ model: "m", messages: [] }, { signal: controller.signal }));
  assert.equal(attempts, 1);
});

test("a network failure on chat is retried like anything else transient", async () => {
  let attempt = 0;
  const fetchImpl = fakeFetch(async () => {
    attempt += 1;
    if (attempt === 1) throw new TypeError("fetch failed");
    return json({}, { status: 200 });
  });
  const client = createLlmClient({ settings: settings(), fetchImpl, sleep: async () => {} });
  assert.equal((await client.chat({ model: "m", messages: [] })).ok, true);
  assert.equal(attempt, 2);
});

test("the client reports the settings it is actually using, normalised", () => {
  const client = createLlmClient({ settings: settings({ baseUrl: "https://llm.example/v1/" }) });
  assert.equal(client.settings().baseUrl, "https://llm.example/v1");
});

test("the origin the client will call can be asked for directly", () => {
  const client = createLlmClient({ settings: settings({ baseUrl: "https://llm.example:8443/v1" }) });
  assert.equal(client.assertOrigin(client.settings()), "https://llm.example:8443");
});

test("a credential never appears in a URL: only in the header", async () => {
  const fetchImpl = fakeFetch(json({ data: [] }));
  const client = createLlmClient({ settings: settings({ apiKey: "super-secret" }), fetchImpl });
  await client.listModels();
  for (const call of fetchImpl.calls) {
    assert.equal(call.url.includes("super-secret"), false);
    assert.equal(call.init.body?.includes("super-secret") ?? false, false);
  }
});

test("a chat connect timeout aborts with TIMEOUT and clears once headers arrive", async () => {
  const fetchImpl = fakeFetch((_url, init) => new Promise((_resolve, reject) => {
    init.signal.addEventListener("abort", () => reject(init.signal.reason), { once: true });
  }));
  const client = createLlmClient({ settings: settings(), fetchImpl, timeoutMs: 10, retries: 0 });
  await assert.rejects(() => client.chat({ model: "m", messages: [] }), (err) => {
    assert.equal(err.code, "TIMEOUT");
    return true;
  });
});
