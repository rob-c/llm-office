// C2: with a base URL configured, the model list and the streamed chat request go to
// that URL with the configured credential — proved against a real HTTP server on
// 127.0.0.1, not against a mocked fetch.
//
// The stub is an OpenAI-compatible server: GET /v1/models and POST /v1/chat/completions
// with `data:` frames. It records the headers and bodies it received, so "the credential
// was sent" is a claim about bytes on the wire.

import assert from "node:assert/strict";
import test from "node:test";
import { DONE, startStub, textChunk } from "../support/stub-server.mjs";
import { CHAT_PATH, LlmError, UNREACHABLE, chatPayload, codeForStatus, createLlmClient, modelsFrom, readErrorBody, retryDelay } from "../src/core/client.js";
import { createNetworkGuard } from "../src/core/guard.js";
import { originOf } from "../src/core/settings.js";
import { streamEvents } from "../src/core/sse.js";

/** The client as the pane builds it: one settings object, one guard, one origin. */
function clientFor(settings, { fetchImpl = fetch, retries = 0 } = {}) {
  const guard = createNetworkGuard({ origin: originOf(settings.baseUrl), fetchImpl });
  const client = createLlmClient({ settings, guard, fetchImpl, retries, sleep: async () => {} });
  return { client, guard };
}

const settingsFor = (baseUrl, extra = {}) => ({ baseUrl, model: "stub-small", authKind: "bearer", apiKey: "", ...extra });

/** A settings object for the tests that only need an origin to be allowed. */
const BASE = { baseUrl: "https://llm.example/v1", model: "stub-small" };

test("the model list is a GET of {base}/models carrying the bearer token", async (t) => {
  const stub = await startStub();
  t.after(() => stub.close());
  const settings = settingsFor(stub.url, { apiKey: "test-key-123" });
  const { client } = clientFor(settings);

  const models = await client.listModels();
  assert.deepEqual(
    models.map((model) => model.id),
    ["stub-small", "stub-large"],
  );

  const request = stub.requests[0];
  assert.equal(request.method, "GET");
  assert.equal(request.path, "/v1/models");
  assert.equal(request.headers.authorization, "Bearer test-key-123");
  assert.equal(request.headers["content-type"], "application/json");
});

test("a chat turn is a POST of {base}/chat/completions, and the stream is read frame by frame", async (t) => {
  const stub = await startStub();
  t.after(() => stub.close());
  const settings = settingsFor(stub.url, { apiKey: "test-key-123" });
  const { client } = clientFor(settings);

  const res = await client.chat(chatPayload({ model: "stub-small", messages: [{ role: "user", content: "hello" }] }));
  const text = [];
  const events = [];
  for await (const event of streamEvents(res)) {
    events.push(event.type);
    if (event.type === "text") text.push(event.text);
  }

  assert.equal(text.join(""), "stub says: hello");
  assert.ok(events.includes("finish"));

  const request = stub.requests[0];
  assert.equal(request.method, "POST");
  assert.equal(request.path, `/v1/${CHAT_PATH}`);
  assert.equal(request.headers.authorization, "Bearer test-key-123");
  assert.equal(request.body.stream, true);
  assert.equal(request.body.model, "stub-small");
  assert.deepEqual(request.body.messages, [{ role: "user", content: "hello" }]);
});

test("basic auth and a custom header are sent instead of the bearer token", async (t) => {
  const stub = await startStub();
  t.after(() => stub.close());

  const basic = settingsFor(stub.url, { authKind: "basic", username: "reader", password: "pässword" });
  const { client: basicClient } = clientFor(basic);
  await basicClient.listModels();
  const expected = `Basic ${Buffer.from("reader:pässword", "utf8").toString("base64")}`;
  assert.equal(stub.requests[0].headers.authorization, expected);

  const header = settingsFor(stub.url, { authKind: "header", headerName: "api-key", headerValue: "local-secret" });
  const { client: headerClient } = clientFor(header);
  await headerClient.listModels();
  assert.equal(stub.requests[1].headers["api-key"], "local-secret");
  assert.equal(stub.requests[1].headers.authorization, undefined);
});

test("a refused key arrives as an AUTH error carrying what the server said", async (t) => {
  const stub = await startStub({ requireKey: "the-right-one" });
  t.after(() => stub.close());
  const { client } = clientFor(settingsFor(stub.url, { apiKey: "wrong" }));

  await assert.rejects(
    () => client.listModels(),
    (error) => {
      assert.equal(error.code, "AUTH");
      assert.equal(error.status, 401);
      assert.match(error.detail, /invalid api key/);
      return true;
    },
  );
});

test("a chat request to an origin the guard did not approve never leaves the machine", async (t) => {
  const approved = await startStub();
  const other = await startStub();
  t.after(() => approved.close());
  t.after(() => other.close());

  // The settings say one server; the guard was built for another. This is the shape of a
  // bug in the pane, and the guard is what makes it harmless.
  const guard = createNetworkGuard({ origin: originOf(approved.url), fetchImpl: fetch });
  const client = createLlmClient({
    settings: settingsFor(other.url, { apiKey: "k" }),
    guard,
    fetchImpl: fetch,
    retries: 0,
    sleep: async () => {},
  });

  await assert.rejects(
    () => client.chat(chatPayload({ model: "stub-small", messages: [{ role: "user", content: "hi" }] })),
    (error) => {
      assert.equal(error.code, "BLOCKED");
      assert.match(error.message, /not the origin the settings name/);
      return true;
    },
  );
  assert.equal(other.requests.length, 0, "the refused origin must receive nothing");
});

test("a server that is not there is reported as unreachable, not as a crash", async (t) => {
  const stub = await startStub();
  const settings = settingsFor(stub.url, { apiKey: "k" });
  const { client } = clientFor(settings);
  await stub.close();

  await assert.rejects(
    () => client.listModels(),
    (error) => {
      assert.equal(error.code, "UNREACHABLE");
      return true;
    },
  );
});

test("a 5xx is retried before any byte has been streamed, and then succeeds", async (t) => {
  const stub = await startStub({
    chat: (_payload, round) =>
      round === 1
        ? { status: 503, body: { error: { message: "loading model" } } }
        : { frames: [textChunk("second time lucky"), DONE] },
  });
  t.after(() => stub.close());

  const settings = settingsFor(stub.url, { apiKey: "k" });
  const { client } = clientFor(settings, { retries: 1 });
  const res = await client.chat(chatPayload({ model: "stub-small", messages: [{ role: "user", content: "hi" }] }));
  const text = [];
  for await (const event of streamEvents(res)) if (event.type === "text") text.push(event.text);

  assert.equal(text.join(""), "second time lucky");
  assert.equal(stub.requests.length, 2);
});

test("a buffered JSON answer where a stream was asked for is still read", async (t) => {
  const stub = await startStub({
    chat: () => ({ json: { choices: [{ index: 0, message: { role: "assistant", content: "one shot" }, finish_reason: "stop" }] } }),
  });
  t.after(() => stub.close());
  const { client } = clientFor(settingsFor(stub.url, { apiKey: "k" }));
  const res = await client.chat(chatPayload({ model: "stub-small", messages: [{ role: "user", content: "hi" }] }));
  const text = [];
  for await (const event of streamEvents(res)) if (event.type === "text") text.push(event.text);
  assert.equal(text.join(""), "one shot");
});

// ────────────────────────────── the error bodies, the delays and the failure names

const response = ({ status = 200, ok = status < 400, text = async () => "", json = async () => ({}), headers = new Headers() } = {}) => ({ status, ok, text, json, headers, redirected: false, url: "https://llm.example/v1" });

test("whatever the server said becomes one short line, whatever shape it said it in", async () => {
  assert.equal(await readErrorBody(response({ text: async () => JSON.stringify({ error: "a plain sentence" }) })), "a plain sentence");
  assert.equal(await readErrorBody(response({ text: async () => JSON.stringify({ error: { message: "nested" } }) })), "nested");
  assert.equal(await readErrorBody(response({ text: async () => JSON.stringify({ detail: "vllm style" }) })), "vllm style");
  assert.equal(await readErrorBody(response({ text: async () => JSON.stringify({ detail: { fault: "structured" } }) })), '{"fault":"structured"}');
  assert.equal(await readErrorBody(response({ text: async () => JSON.stringify({ message: "ollama style" }) })), "ollama style");
  // Not JSON at all: a proxy's HTML page, or one long sentence with newlines in it.
  assert.equal(await readErrorBody(response({ text: async () => "  <h1>502 Bad\nGateway</h1>  " })), "<h1>502 Bad Gateway</h1>");
  // A body that cannot even be read is no detail rather than a second failure.
  assert.equal(
    await readErrorBody(
      response({
        text: async () => {
          throw new Error("connection reset");
        },
      }),
    ),
    "",
  );
  // It is a detail line, not a document.
  assert.equal((await readErrorBody(response({ text: async () => "x".repeat(900) }))).length, 300);
});

test("a model list is a list, however the server nests it, and two shapes are the same list", () => {
  assert.deepEqual(modelsFrom({ data: [{ id: "a", owned_by: "stub" }, { name: "b" }] }), [
    { id: "a", name: "a", ownedBy: "stub" },
    { id: "", name: "b", ownedBy: "" },
  ].filter((model) => model.id));
  assert.deepEqual(modelsFrom([{ id: "a" }, "b", { id: "" }]), [
    { id: "a", name: "a", ownedBy: "" },
    { id: "b", name: "b", ownedBy: "" },
  ]);
  assert.deepEqual(modelsFrom(null), []);
  assert.deepEqual(modelsFrom({}), []);
});

test("how long to wait is the server's Retry-After when it gives one, and a doubling backoff when it does not", () => {
  const retryAfter = retryDelay(1, "2");
  assert.ok(retryAfter >= 2000 && retryAfter < 2200, `a two-second wait, plus jitter — got ${retryAfter}`);
  // An HTTP-date, as a date and as one already in the past.
  // An HTTP-date has second resolution, so it is "about three seconds", not exactly three.
  const at = new Date(Date.now() + 3000).toUTCString();
  const dated = retryDelay(1, at);
  assert.ok(dated >= 1900 && dated <= 3200, `a date is honoured as a delay from now — got ${dated}`);
  assert.ok(retryDelay(1, new Date(Date.now() - 5000).toUTCString()) < 200, "a date in the past means go now");
  assert.ok(!Number.isNaN(retryDelay(1, "not a date or a number")), "an unreadable Retry-After still yields a delay");
  // Never longer than the cap, and never shorter than nothing.
  assert.ok(retryDelay(1, "600") <= 8000 + 150);
  assert.ok(retryDelay(20) <= 8000 + 150, "the doubling backoff is capped");
  assert.ok(retryDelay(1) >= 500);
});

test("a list that is not JSON is a bad response, named as one", async () => {
  const client = createLlmClient({
    settings: { ...BASE, authKind: "none" },
    fetchImpl: async () => response({ json: async () => { throw new SyntaxError("Unexpected token <"); } }),
    retries: 0,
  });
  const error = await client.listModels().then(() => null, (reason) => reason);
  assert.equal(error.code, "BAD_RESPONSE");
  assert.match(error.message, /The model list was not JSON/);
});

test("a failure that arrives without a response is named by what it was", async () => {
  const timeout = Object.assign(new Error("The operation was aborted due to timeout"), { name: "TimeoutError" });
  const client = createLlmClient({ settings: { ...BASE, authKind: "none" }, fetchImpl: async () => { throw timeout; }, retries: 0 });
  const timedOut = await client.listModels().then(() => null, (error) => error);
  assert.equal(timedOut.code, "TIMEOUT");
  assert.match(timedOut.message, /No answer from .* in time/);

  const blocked = Object.assign(new TypeError("refused by the llm-office network guard: https://elsewhere.example/"), { name: "TypeError" });
  const guarded = createLlmClient({ settings: { ...BASE, authKind: "none" }, fetchImpl: async () => { throw blocked; }, retries: 0 });
  const refused = await guarded.listModels().then(() => null, (error) => error);
  assert.equal(refused.code, "BLOCKED");
  assert.match(refused.message, /network guard/, "a guard's own words are passed on rather than replaced");

  const plain = createLlmClient({ settings: { ...BASE, authKind: "none" }, fetchImpl: async () => { throw new Error("socket hang up"); }, retries: 0 });
  const unreachable = await plain.listModels().then(() => null, (error) => error);
  assert.equal(unreachable.code, "UNREACHABLE");
  assert.equal(unreachable.message, UNREACHABLE, "a browser cannot tell the three apart, and the message says so");
});

test("a retryable status is retried, a refused one is not, and a stop is never retried", async () => {
  let attempts = 0;
  const retrying = createLlmClient({
    settings: { ...BASE, authKind: "none" },
    fetchImpl: async () => {
      attempts += 1;
      if (attempts === 1) return response({ status: 429, headers: new Headers({ "retry-after": "0" }) });
      return response({ ok: true, status: 200 });
    },
    retries: 1,
    sleep: async () => {},
  });
  assert.equal((await retrying.chat({ model: "m", messages: [] })).status, 200);
  assert.equal(attempts, 2, "a 429 asks for another attempt");

  let badRequests = 0;
  const once = createLlmClient({
    settings: { ...BASE, authKind: "none" },
    fetchImpl: async () => {
      badRequests += 1;
      return response({ status: 400, text: async () => "bad model" });
    },
    retries: 3,
    sleep: async () => {},
  });
  const error = await once.chat({ model: "m", messages: [] }).then(() => null, (reason) => reason);
  assert.equal(error.code, "BAD_REQUEST");
  assert.equal(badRequests, 1, "a 400 will not get better by asking again");

  // The person pressed Stop: the abort is handed back, and no second request is made.
  const controller = new AbortController();
  controller.abort();
  let aborted = 0;
  const stopped = createLlmClient({
    settings: { ...BASE, authKind: "none" },
    fetchImpl: async () => {
      aborted += 1;
      throw Object.assign(new Error("aborted"), { name: "AbortError" });
    },
    retries: 3,
    sleep: async () => {},
  });
  const abortError = await stopped.chat({ model: "m", messages: [] }, { signal: controller.signal }).then(() => null, (reason) => reason);
  assert.equal(abortError.name, "AbortError", "the caller's own abort is passed through untouched");
  assert.equal(aborted, 1, "and never retried");
});

test("a connection that drops before any byte is read is tried again, then reported", async () => {
  let attempts = 0;
  const flaky = createLlmClient({
    settings: { ...BASE, authKind: "none" },
    fetchImpl: async () => {
      attempts += 1;
      if (attempts < 2) throw new TypeError("socket hang up");
      return response({ ok: true, status: 200 });
    },
    retries: 1,
    sleep: async () => {},
  });
  assert.equal((await flaky.chat({ model: "m", messages: [] })).status, 200, "the second attempt is the answer");
  assert.equal(attempts, 2);

  // Every attempt fails: the last failure is what the person is told about.
  const dead = createLlmClient({
    settings: { ...BASE, authKind: "none" },
    fetchImpl: async () => {
      throw new TypeError("socket hang up");
    },
    retries: 1,
    sleep: async () => {},
  });
  const error = await dead.chat({ model: "m", messages: [] }).then(() => null, (reason) => reason);
  assert.equal(error.code, "UNREACHABLE");
});

test("every status the pane branches on is named, and an unexpected one is upstream", () => {
  assert.equal(codeForStatus(401), "AUTH");
  assert.equal(codeForStatus(403), "AUTH");
  assert.equal(codeForStatus(404), "NOT_FOUND");
  assert.equal(codeForStatus(429), "RATE_LIMIT");
  assert.equal(codeForStatus(408), "TIMEOUT");
  assert.equal(codeForStatus(504), "TIMEOUT");
  assert.equal(codeForStatus(418), "BAD_REQUEST", "a 4xx nobody has a rule for is still the request's fault");
  assert.equal(codeForStatus(500), "UPSTREAM");
  assert.equal(codeForStatus(302), "UPSTREAM");
  assert.equal(codeForStatus(0), "UPSTREAM");
});

test("with no base URL there is nothing to call, and the pane is told which of the two is missing", async () => {
  const client = createLlmClient({ settings: { ...BASE, baseUrl: "", authKind: "none" }, fetchImpl: async () => assert.fail("no request may be made"), retries: 0 });
  const error = await client.listModels().then(() => null, (reason) => reason);
  assert.equal(error.code, "NOT_CONFIGURED");
  assert.match(error.message, /No usable base URL/);
  assert.throws(() => client.assertOrigin({ baseUrl: "", authKind: "none" }), /No usable base URL/, "and it refuses before any request exists");
  assert.equal(client.assertOrigin({ baseUrl: "https://llm.example/v1" }), "https://llm.example");
});

test("an error the client already understands is not wrapped again", async () => {
  const already = new LlmError("the guard said no", { status: 0, code: "BLOCKED" });
  const client = createLlmClient({
    settings: { ...BASE, authKind: "none" },
    fetchImpl: async () => {
      throw already;
    },
    retries: 0,
  });
  const error = await client.chat({ model: "m", messages: [] }).then(() => null, (reason) => reason);
  assert.equal(error, already, "the same error object comes back");
});

test("a failure that is not an Error at all is still described as unreachable", async () => {
  const client = createLlmClient({
    settings: { ...BASE, authKind: "none" },
    fetchImpl: async () => {
      throw { code: "E_ODD" };
    },
    retries: 0,
  });
  const error = await client.listModels().then(() => null, (reason) => reason);
  assert.equal(error.code, "UNREACHABLE");
  assert.equal(error.detail, "[object Object]", "what was thrown is kept as the detail, whatever it was");
});

test("a payload carries the tools, the temperature and the token limit only when they are given", () => {
  const tools = [{ type: "function", function: { name: "read_selection" } }];
  const full = chatPayload({ model: "m", messages: [], tools, temperature: 0.2, maxTokens: 100 });
  assert.deepEqual(full, { model: "m", messages: [], stream: true, tools, tool_choice: "auto", temperature: 0.2, max_tokens: 100 });
  // An empty tool list is not a tool list: a server that is offered zero functions is offered none.
  assert.equal("tools" in chatPayload({ model: "m", messages: [], tools: [] }), false);
  assert.equal("temperature" in chatPayload({ model: "m", messages: [], temperature: "warm" }), false, "a temperature that is not a number is not sent");
  assert.equal("max_tokens" in chatPayload({ model: "m", messages: [], maxTokens: "lots" }), false);
});

test("a retryable status on the last attempt is the answer, not another retry", async () => {
  let attempts = 0;
  const client = createLlmClient({
    settings: { ...BASE, authKind: "none" },
    fetchImpl: async () => {
      attempts += 1;
      return response({ status: 503, text: async () => "the model is loading" });
    },
    retries: 0,
    sleep: async () => assert.fail("there is no attempt left to wait for"),
  });
  const error = await client.chat({ model: "m", messages: [] }).then(() => null, (reason) => reason);
  assert.equal(attempts, 1);
  assert.equal(error.status, 503);
  assert.equal(error.code, "UPSTREAM");
  assert.equal(error.detail, "the model is loading");
});
