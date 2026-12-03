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
import { CHAT_PATH, chatPayload, createLlmClient } from "../src/core/client.js";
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
