// The conversational tool layer: which tools are offered, and what one call returns.
//
// This is the older, single-document tool set (read the selection, insert text, a handful of
// Excel and Word verbs) that runs beside the catalogue. Its two promises are small and worth
// pinning: the offered list follows the two settings exactly, and a tool result is always a
// string with `ok`, including when the tool failed — because that string is what the model
// reads before deciding what to say next.

import assert from "node:assert/strict";
import test from "node:test";
import {
  MAX_SELECTION_CHARS,
  READ_SELECTION_TOOL,
  collectToolCalls,
  createToolRunner,
  runTurn,
  systemPromptFor,
  toolsFor,
} from "../src/core/tools.js";

const NAMES = (tools) => tools.map((t) => t.function.name);

/** A settings object with the two switches set. */
const settings = (over = {}) => ({ toolsEnabled: true, allowWrites: false, ...over });

/** One SSE response of OpenAI-compatible chunks, then [DONE]. */
function sse(chunks) {
  return new Response(`${chunks.map((c) => `data: ${JSON.stringify(c)}\n\n`).join("")}data: [DONE]\n\n`, {
    headers: { "content-type": "text/event-stream" },
  });
}

const textChunk = (content) => ({ choices: [{ delta: { content } }] });
const callChunk = (index, id, name, args) => ({
  choices: [{ delta: { tool_calls: [{ index, id, function: { name, arguments: args } }] } }],
});

/** A host that records what was asked of it. */
function fakeHost(over = {}) {
  const calls = [];
  const record = (name) => async (args) => {
    calls.push([name, args]);
    return over[name] ?? { ok: true };
  };
  return {
    calls,
    readSelection: async () => {
      calls.push(["readSelection", null]);
      return over.selection ?? { text: "hello" };
    },
    insertText: record("insertText"),
    excelGetWorkbookInfo: record("excelGetWorkbookInfo"),
    excelReadRange: record("excelReadRange"),
    excelWriteRange: record("excelWriteRange"),
    excelFormatRange: record("excelFormatRange"),
    excelCreateTable: record("excelCreateTable"),
    excelClearRange: record("excelClearRange"),
    excelManageSheet: record("excelManageSheet"),
    wordReadDocument: record("wordReadDocument"),
    wordInsertTable: record("wordInsertTable"),
  };
}

// ─────────────────────────────────────────────────────── which tools are offered

test("with tools off, no tool is offered at all", () => {
  assert.deepEqual(toolsFor(settings({ toolsEnabled: false }), "excel"), []);
  assert.deepEqual(toolsFor(null, "excel"), []);
  assert.deepEqual(toolsFor(undefined, "word"), []);
});

test("Excel read-only offers exactly the three readers", () => {
  assert.deepEqual(NAMES(toolsFor(settings(), "excel")), ["excel_get_workbook_info", "excel_read_range", "read_selection"]);
});

test("Excel with writes offers the readers first, then the writers", () => {
  const names = NAMES(toolsFor(settings({ allowWrites: true }), "excel"));
  assert.deepEqual(names.slice(0, 3), ["excel_get_workbook_info", "excel_read_range", "read_selection"]);
  for (const writer of ["excel_write_range", "excel_format_range", "excel_create_table", "excel_clear_range", "excel_manage_sheet"]) {
    assert.ok(names.includes(writer), writer);
  }
});

test("Word read-only offers the two readers", () => {
  assert.deepEqual(NAMES(toolsFor(settings(), "word")), ["read_selection", "word_read_document"]);
});

test("Word with writes adds insert_text and the table builder", () => {
  assert.deepEqual(NAMES(toolsFor(settings({ allowWrites: true }), "word")), [
    "read_selection",
    "word_read_document",
    "insert_text",
    "word_insert_table",
  ]);
});

test("an unknown host gets the smallest useful set", () => {
  assert.deepEqual(NAMES(toolsFor(settings(), "generic")), ["read_selection"]);
  assert.deepEqual(NAMES(toolsFor(settings({ allowWrites: true }))), ["read_selection", "insert_text"]);
});

test("every offered tool is in OpenAI function format with an object schema", () => {
  for (const tool of toolsFor(settings({ allowWrites: true }), "excel")) {
    assert.equal(tool.type, "function");
    assert.equal(typeof tool.function.description, "string");
    assert.equal(tool.function.parameters.type, "object");
  }
});

test("the reader declares the truncation limit it will apply", () => {
  const description = READ_SELECTION_TOOL.function.description;
  assert.match(description, /up to 4000 characters/);
  assert.equal(MAX_SELECTION_CHARS, 4000);
});

test("the write tool asks for a 2-D array of rows, because one cell is the classic mistake", () => {
  const write = toolsFor(settings({ allowWrites: true }), "excel").find((t) => t.function.name === "excel_write_range");
  assert.match(write.function.description, /2-D|2D|array of rows/i);
  assert.deepEqual(write.function.parameters.required, ["values"]);
});

// ─────────────────────────────────────────────────────── the host-aware prompt

test("the prompt names the Office app the pane is in", () => {
  assert.match(systemPromptFor(settings(), "excel"), /^You are an assistant running inside Microsoft Excel/);
  assert.match(systemPromptFor(settings(), "word"), /^You are an assistant running inside Microsoft Word/);
  assert.match(systemPromptFor(settings(), "powerpoint"), /^You are an assistant running inside Microsoft PowerPoint/);
});

test("tools off says so, and says where to turn them on", () => {
  const prompt = systemPromptFor(settings({ toolsEnabled: false }), "excel");
  assert.match(prompt, /Document tools are currently turned off in Settings/);
});

test("read-only says editing is disabled rather than leaving the model to guess", () => {
  const prompt = systemPromptFor(settings(), "excel");
  assert.match(prompt, /read-only Excel tools/);
  assert.match(prompt, /enable editing in Settings/);
});

test("write access tells the model how to write a table, and to pass numbers as numbers", () => {
  const prompt = systemPromptFor(settings({ allowWrites: true }), "excel");
  assert.match(prompt, /2D array of rows/);
  assert.match(prompt, /Pass numbers as JSON numbers/);
  assert.match(prompt, /formulas as strings starting with `=`/);
});

test("Word with writes points at the table tool when a table is asked for", () => {
  assert.match(systemPromptFor(settings({ allowWrites: true }), "word"), /word_insert_table` whenever the user asks for a table/);
});

test("Word with no tools on gets the first line only", () => {
  assert.equal(systemPromptFor(settings({ toolsEnabled: false }), "word"), "You are an assistant running inside Microsoft Word via the llm-office task pane.");
});

test("a host with nothing host-specific to say gets an empty prompt", () => {
  assert.equal(systemPromptFor(settings(), "other"), "");
});

// ─────────────────────────────────────────────────────── assembling streamed calls

test("streamed tool-call pieces are assembled in index order", () => {
  const accumulator = new Map([
    [1, { id: "b", name: "second", arguments: "{}" }],
    [0, { id: "a", name: "first", arguments: '{"x":1}' }],
  ]);
  assert.deepEqual(collectToolCalls(accumulator), [
    { index: 0, id: "a", type: "function", function: { name: "first", arguments: '{"x":1}' } },
    { index: 1, id: "b", type: "function", function: { name: "second", arguments: "{}" } },
  ]);
});

test("a call that arrives without an id gets a deterministic one", () => {
  assert.equal(collectToolCalls(new Map([[2, { name: "n" }]]))[0].id, "call_2");
});

test("a call with no arguments at all becomes an empty object", () => {
  assert.equal(collectToolCalls(new Map([[0, { name: "n", arguments: "" }]]))[0].function.arguments, "{}");
});

test("a call without a name is dropped, because there is nothing to run", () => {
  assert.deepEqual(collectToolCalls(new Map([[0, { id: "a", arguments: "{}" }]])), []);
});

test("an empty accumulator is no calls", () => {
  assert.deepEqual(collectToolCalls(new Map()), []);
});

// ─────────────────────────────────────────────────────── one tool call

test("read_selection returns the selection as a JSON string", async () => {
  const runner = createToolRunner({ host: fakeHost({ selection: { text: "Revenue" } }) });
  const result = await runner({ name: "read_selection", arguments: "{}" });
  assert.equal(result.ok, true);
  assert.equal(JSON.parse(result.content).selection, "Revenue");
});

test("a long selection is truncated, and the result says that it was", async () => {
  const long = "x".repeat(MAX_SELECTION_CHARS + 100);
  const runner = createToolRunner({ host: fakeHost({ selection: { text: long } }) });
  const payload = JSON.parse((await runner({ name: "read_selection" })).content);
  assert.equal(payload.truncated, true);
  assert.match(payload.selection, /…\(truncated\)$/);
});

test("a selection with an address carries its values and formulas too", async () => {
  const selection = { text: "a", sheet: "Sheet1", address: "B2", values: [[1]], formulas: [["=1"]] };
  const runner = createToolRunner({ host: fakeHost({ selection }) });
  const payload = JSON.parse((await runner({ name: "read_selection" })).content);
  assert.deepEqual(payload, { selection: "a", truncated: false, sheet: "Sheet1", address: "B2", values: [[1]], formulas: [["=1"]] });
});

test("insert_text with no text is refused rather than inserting nothing", async () => {
  const host = fakeHost();
  const runner = createToolRunner({ host });
  const result = await runner({ name: "insert_text", arguments: "{}" });
  assert.equal(result.ok, false);
  assert.equal(result.content, "error: text is required");
  assert.equal(host.calls.length, 0);
});

test("insert_text reports the address the text landed at when the host knows it", async () => {
  const runner = createToolRunner({ host: fakeHost({ insertText: { address: "A1" } }) });
  assert.deepEqual(JSON.parse((await runner({ name: "insert_text", arguments: '{"text":"hi"}' })).content), { address: "A1" });
});

test("insert_text without an address reports how much went in", async () => {
  const runner = createToolRunner({ host: fakeHost({ insertText: { ok: true } }) });
  assert.deepEqual(JSON.parse((await runner({ name: "insert_text", arguments: '{"text":"hello"}' })).content), { ok: true, inserted: 5 });
});

test("excel_write_range refuses an empty values array", async () => {
  const host = fakeHost();
  const result = await createToolRunner({ host })({ name: "excel_write_range", arguments: '{"values":[]}' });
  assert.equal(result.ok, false);
  assert.match(result.content, /values must be a non-empty 2D array/);
  assert.equal(host.calls.length, 0);
});

test("excel_write_range also accepts data or rows as the matrix, for older callers", async () => {
  const host = fakeHost();
  const runner = createToolRunner({ host });
  await runner({ name: "excel_write_range", arguments: '{"data":[[1]]}' });
  await runner({ name: "excel_write_range", arguments: '{"rows":[[2]]}' });
  assert.equal(host.calls.length, 2);
});

test("excel_write_range passes the sheet through to the host", async () => {
  const host = fakeHost();
  await createToolRunner({ host })({ name: "excel_write_range", arguments: '{"values":[[1]],"sheet":"Sales"}' });
  assert.deepEqual(host.calls[0], ["excelWriteRange", { range: undefined, values: [[1]], sheet: "Sales", autoFit: undefined }]);
});

test("word_insert_table needs rows, and says what a row is", async () => {
  const result = await createToolRunner({ host: fakeHost() })({ name: "word_insert_table", arguments: "{}" });
  assert.equal(result.ok, false);
  assert.match(result.content, /rows must be a non-empty 2D array/);
});

test("every reader and writer is dispatched to its own host method", async () => {
  const host = fakeHost();
  const runner = createToolRunner({ host });
  for (const name of [
    "excel_get_workbook_info",
    "excel_read_range",
    "excel_format_range",
    "excel_create_table",
    "excel_clear_range",
    "excel_manage_sheet",
    "word_read_document",
  ]) {
    const result = await runner({ name, arguments: "{}" });
    assert.equal(result.ok, true, name);
  }
  assert.equal(host.calls.length, 7);
});

test("an unknown tool is an error string, not a throw", async () => {
  const result = await createToolRunner({ host: fakeHost() })({ name: "excel_teleport", arguments: "{}" });
  assert.deepEqual(result, { ok: false, content: "error: no tool named excel_teleport" });
});

test("arguments that are not JSON are refused before the host is touched", async () => {
  const host = fakeHost();
  const result = await createToolRunner({ host })({ name: "read_selection", arguments: "{oops" });
  assert.equal(result.ok, false);
  assert.match(result.content, /arguments for read_selection were not valid JSON/);
  assert.equal(host.calls.length, 0);
});

test("a host that throws becomes a failed result carrying its message", async () => {
  const host = fakeHost();
  host.excelReadRange = async () => {
    throw new Error("the sheet is protected");
  };
  const result = await createToolRunner({ host })({ name: "excel_read_range", arguments: "{}" });
  assert.deepEqual(result, { ok: false, content: "error: the sheet is protected" });
});

test("a call given in the OpenAI shape works just as well", async () => {
  const runner = createToolRunner({ host: fakeHost({ selection: { text: "x" } }) });
  const result = await runner({ function: { name: "read_selection", arguments: "{}" } });
  assert.equal(result.ok, true);
});

// ─────────────────────────────────────────────────────── one user turn

test("a turn with no tool calls returns the text and the conversation", async () => {
  const client = { chat: async () => sse([textChunk("Hello.")]) };
  const turn = await runTurn({ client, model: "m", messages: [{ role: "user", content: "hi" }] });
  assert.equal(turn.text, "Hello.");
  assert.equal(turn.rounds, 1);
  assert.equal(turn.toolCalls.length, 0);
});

test("the system prompt is prepended to the request, not to the caller's history", async () => {
  const seen = [];
  const client = {
    chat: async (payload) => {
      seen.push(payload.messages);
      return sse([textChunk("ok")]);
    },
  };
  const messages = [{ role: "user", content: "hi" }];
  await runTurn({ client, model: "m", messages, systemPrompt: "be brief" });
  assert.equal(seen[0][0].role, "system");
  assert.equal(messages.length, 1);
});

test("a history that already begins with a system message is not given a second one", async () => {
  const seen = [];
  const client = {
    chat: async (payload) => {
      seen.push(payload.messages);
      return sse([textChunk("ok")]);
    },
  };
  await runTurn({ client, model: "m", messages: [{ role: "system", content: "s" }, { role: "user", content: "hi" }], systemPrompt: "x" });
  assert.equal(seen[0].filter((m) => m.role === "system").length, 1);
});

test("without a runner the tools are not offered at all, so no model can call one", async () => {
  const seen = [];
  const client = {
    chat: async (payload) => {
      seen.push(payload);
      return sse([textChunk("ok")]);
    },
  };
  await runTurn({ client, model: "m", messages: [], tools: toolsFor(settings({ allowWrites: true }), "excel") });
  assert.equal("tools" in seen[0], false);
});

test("a tool round runs the tool and sends its result back to the model", async () => {
  const seen = [];
  let round = 0;
  const client = {
    chat: async (payload) => {
      seen.push(payload);
      round += 1;
      return round === 1 ? sse([callChunk(0, "c1", "read_selection", "{}"), { choices: [{ finish_reason: "tool_calls" }] }]) : sse([textChunk("It says hello.")]);
    },
  };
  const turn = await runTurn({
    client,
    model: "m",
    messages: [{ role: "user", content: "read it" }],
    tools: toolsFor(settings(), "excel"),
    runner: createToolRunner({ host: fakeHost({ selection: { text: "hello" } }) }),
  });
  assert.equal(turn.rounds, 2);
  assert.equal(turn.toolCalls.length, 1);
  const toolMessage = seen[1].messages.find((m) => m.role === "tool");
  assert.equal(toolMessage.tool_call_id, "c1");
  assert.match(toolMessage.content, /hello/);
});

test("the pane is told when a tool starts and when it returns", async () => {
  const events = [];
  let round = 0;
  const client = { chat: async () => (++round === 1 ? sse([callChunk(0, "c1", "read_selection", "{}")]) : sse([textChunk("done")])) };
  await runTurn({
    client,
    model: "m",
    messages: [],
    tools: toolsFor(settings(), "excel"),
    runner: createToolRunner({ host: fakeHost() }),
    onEvent: (e) => events.push(e.type),
  });
  assert.deepEqual(events.filter((t) => t.startsWith("tool")), ["tool_start", "tool_result"]);
});

test("a failing tool still gets its result into the conversation, so the model can react", async () => {
  let round = 0;
  const client = { chat: async () => (++round === 1 ? sse([callChunk(0, "c1", "read_selection", "{}")]) : sse([textChunk("I could not read it.")])) };
  const turn = await runTurn({
    client,
    model: "m",
    messages: [],
    tools: toolsFor(settings(), "excel"),
    runner: async () => ({ ok: false, content: "error: no host" }),
  });
  assert.equal(turn.toolCalls.length, 1);
  assert.equal(turn.messages.find((m) => m.role === "tool").content, "error: no host");
});

test("a turn is bounded by maxRounds rather than looping while a model keeps calling tools", async () => {
  let calls = 0;
  const client = {
    chat: async () => {
      calls += 1;
      return sse([callChunk(0, `c${calls}`, "read_selection", "{}")]);
    },
  };
  const turn = await runTurn({
    client,
    model: "m",
    messages: [],
    tools: toolsFor(settings(), "excel"),
    runner: createToolRunner({ host: fakeHost() }),
    maxRounds: 3,
  });
  assert.equal(turn.rounds, 3);
  assert.equal(calls, 3);
});

test("an error frame ends the turn with an error carrying the server's status", async () => {
  const client = { chat: async () => sse([{ error: { message: "rate limited", code: 429 } }]) };
  await assert.rejects(() => runTurn({ client, model: "m", messages: [] }), (err) => {
    assert.equal(err.code, "UPSTREAM");
    assert.equal(err.status, 429);
    assert.match(err.message, /rate limited/);
    return true;
  });
});

test("the caller's messages are copied, not mutated by the turn", async () => {
  const schedule = [
    sse([callChunk(0, "c1", "read_selection", "{}")]),
    sse([textChunk("done")]),
  ];
  const client = { chat: async () => schedule.shift() };
  const messages = [{ role: "user", content: "hi" }];
  await runTurn({ client, model: "m", messages, tools: toolsFor(settings(), "excel"), runner: createToolRunner({ host: fakeHost() }) });
  assert.equal(messages.length, 1);
});
