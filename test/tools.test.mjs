// Tool calling: the model is offered two functions, the streamed `tool_calls` are put
// together, run against a fake document, and their results go back for another round.
//
// The stub server is the same one the client tests use; the document is a plain object,
// so the whole loop is checked without an Office host.

import assert from "node:assert/strict";
import test from "node:test";
import { DONE, frame, startStub, textChunk, toolChunk } from "../support/stub-server.mjs";
import { chatPayload, createLlmClient } from "../src/core/client.js";
import { createNetworkGuard } from "../src/core/guard.js";
import { originOf } from "../src/core/settings.js";
import {
  EXCEL_CLEAR_RANGE_TOOL,
  EXCEL_CREATE_TABLE_TOOL,
  EXCEL_FORMAT_RANGE_TOOL,
  EXCEL_GET_WORKBOOK_INFO_TOOL,
  EXCEL_MANAGE_SHEET_TOOL,
  EXCEL_READ_RANGE_TOOL,
  EXCEL_WRITE_RANGE_TOOL,
  INSERT_TEXT_TOOL,
  READ_SELECTION_TOOL,
  WORD_INSERT_TABLE_TOOL,
  WORD_READ_DOCUMENT_TOOL,
  collectToolCalls,
  createToolRunner,
  runTurn,
  systemPromptFor,
  toolsFor,
} from "../src/core/tools.js";
import { createOfficeHost, formatMatrixAsTsv, normalizeMatrix, parseTextForExcel, splitSheetRange } from "../src/ui/office-host.js";

function clientFor(baseUrl) {
  const settings = { baseUrl, model: "stub-small", authKind: "bearer", apiKey: "k" };
  const guard = createNetworkGuard({ origin: originOf(baseUrl), fetchImpl: fetch });
  return createLlmClient({ settings, guard, fetchImpl: fetch, retries: 0, sleep: async () => {} });
}

function fakeHost({ selection = "the selected sentence", failInsert = false } = {}) {
  const writes = [];
  return {
    writes,
    async readSelection() {
      return { text: selection };
    },
    async insertText(text) {
      if (failInsert) throw new Error("the document is read-only");
      writes.push(text);
    },
  };
}

test("which tools are offered follows the two settings exactly", () => {
  assert.deepEqual(toolsFor({ toolsEnabled: false, allowWrites: true }), []);
  assert.deepEqual(toolsFor({ toolsEnabled: true, allowWrites: false }), [READ_SELECTION_TOOL]);
  assert.deepEqual(toolsFor({ toolsEnabled: true, allowWrites: true }), [READ_SELECTION_TOOL, INSERT_TEXT_TOOL]);
});

test("a tool round: the call is assembled, run, and its result sent back", async (t) => {
  const stub = await startStub({
    chat: (_body, round) =>
      round === 1
        ? {
            frames: [
              toolChunk(0, { id: "call_1", name: "insert_text" }),
              toolChunk(0, { args: '{"text":"Written' }),
              toolChunk(0, { args: ' by the model"}' }),
              textChunk("", { finish_reason: "tool_calls" }),
              DONE,
            ],
          }
        : { frames: [textChunk("Done."), textChunk("", { finish_reason: "stop" }), DONE] },
  });
  t.after(() => stub.close());

  const host = fakeHost();
  const events = [];
  const result = await runTurn({
    client: clientFor(stub.url),
    model: "stub-small",
    messages: [{ role: "user", content: "write a sentence" }],
    tools: toolsFor({ toolsEnabled: true, allowWrites: true }),
    runner: createToolRunner({ host }),
    onEvent: (event) => events.push(event.type),
  });

  assert.equal(result.text, "Done.");
  assert.equal(result.rounds, 2);
  assert.deepEqual(host.writes, ["Written by the model"]);
  assert.ok(events.includes("tool_start"));
  assert.ok(events.includes("tool_result"));

  const [first, second] = stub.requests;
  assert.equal(first.body.tool_choice, "auto");
  assert.equal(first.body.tools.length, 2);
  assert.equal(first.body.tools[0].function.name, "read_selection");

  // The second request is the conversation after the tool ran.
  const assistant = second.body.messages.at(-2);
  assert.equal(assistant.role, "assistant");
  assert.equal(assistant.tool_calls[0].id, "call_1");
  assert.equal(assistant.tool_calls[0].function.arguments, '{"text":"Written by the model"}');
  const toolMessage = second.body.messages.at(-1);
  assert.equal(toolMessage.role, "tool");
  assert.equal(toolMessage.tool_call_id, "call_1");
  assert.deepEqual(JSON.parse(toolMessage.content), { ok: true, inserted: "Written by the model".length });
});

test("a tool that fails reports the failure to the model instead of pretending", async () => {
  const runner = createToolRunner({ host: fakeHost({ failInsert: true }) });
  const result = await runner({ name: "insert_text", arguments: '{"text":"x"}' });
  assert.equal(result.ok, false);
  assert.match(result.content, /read-only/);
});

test("reading the selection truncates, and says that it did", async () => {
  const runner = createToolRunner({ host: fakeHost({ selection: "z".repeat(9000) }) });
  const result = await runner({ name: "read_selection", arguments: "{}" });
  const body = JSON.parse(result.content);
  assert.equal(body.truncated, true);
  assert.ok(body.selection.startsWith("z".repeat(4000)));
  assert.ok(body.selection.endsWith("(truncated)"));
  assert.ok(body.selection.length < 4100);
});

test("an unknown tool, or arguments that are not JSON, come back as an error string", async () => {
  const runner = createToolRunner({ host: fakeHost() });
  assert.match((await runner({ name: "delete_everything", arguments: "{}" })).content, /no tool named delete_everything/);
  assert.match((await runner({ name: "insert_text", arguments: "{not json" })).content, /not valid JSON/);
});

test("without a runner the tools are not offered at all, so no model can call one", async (t) => {
  const stub = await startStub();
  t.after(() => stub.close());
  const result = await runTurn({
    client: clientFor(stub.url),
    model: "stub-small",
    messages: [{ role: "user", content: "hello" }],
    tools: toolsFor({ toolsEnabled: true, allowWrites: true }),
    runner: null,
  });
  assert.equal(stub.requests[0].body.tools, undefined);
  assert.equal(result.text, "stub says: hello");
});

test("a payload is what an OpenAI-compatible server expects", () => {
  const payload = chatPayload({ model: "m", messages: [{ role: "user", content: "hi" }], tools: [READ_SELECTION_TOOL] });
  assert.deepEqual(payload, {
    model: "m",
    messages: [{ role: "user", content: "hi" }],
    stream: true,
    tools: [READ_SELECTION_TOOL],
    tool_choice: "auto",
  });
});

test("host-aware toolsFor offers Excel and Word tools while still gating writes behind allowWrites", () => {
  assert.deepEqual(toolsFor({ toolsEnabled: false, allowWrites: true }, "excel"), []);
  assert.deepEqual(toolsFor({ toolsEnabled: true, allowWrites: false }, "excel"), [
    EXCEL_GET_WORKBOOK_INFO_TOOL,
    EXCEL_READ_RANGE_TOOL,
    READ_SELECTION_TOOL,
  ]);
  assert.deepEqual(toolsFor({ toolsEnabled: true, allowWrites: true }, "excel"), [
    EXCEL_GET_WORKBOOK_INFO_TOOL,
    EXCEL_READ_RANGE_TOOL,
    READ_SELECTION_TOOL,
    EXCEL_WRITE_RANGE_TOOL,
    EXCEL_FORMAT_RANGE_TOOL,
    EXCEL_CREATE_TABLE_TOOL,
    EXCEL_CLEAR_RANGE_TOOL,
    EXCEL_MANAGE_SHEET_TOOL,
  ]);
  assert.deepEqual(toolsFor({ toolsEnabled: true, allowWrites: false }, "word"), [
    READ_SELECTION_TOOL,
    WORD_READ_DOCUMENT_TOOL,
  ]);
  assert.deepEqual(toolsFor({ toolsEnabled: true, allowWrites: true }, "word"), [
    READ_SELECTION_TOOL,
    WORD_READ_DOCUMENT_TOOL,
    INSERT_TEXT_TOOL,
    WORD_INSERT_TABLE_TOOL,
  ]);
});

test("systemPromptFor names the active Office host and reflects write permissions", () => {
  const excelWrite = systemPromptFor({ toolsEnabled: true, allowWrites: true }, "excel");
  assert.match(excelWrite, /Microsoft Excel/);
  assert.match(excelWrite, /excel_write_range/);
  const excelReadOnly = systemPromptFor({ toolsEnabled: true, allowWrites: false }, "excel");
  assert.match(excelReadOnly, /read-only/i);
  assert.match(systemPromptFor({ toolsEnabled: true, allowWrites: true }, "word"), /word_insert_table/);
  assert.equal(systemPromptFor({ toolsEnabled: true, allowWrites: true }, "none"), "");
});

test("Excel matrix helpers normalize jagged rows, split sheet prefixes, and parse TSV tables", () => {
  assert.deepEqual(normalizeMatrix([["Name", "Score"], ["Ada", 95], ["Average"]]), {
    matrix: [
      ["Name", "Score"],
      ["Ada", 95],
      ["Average", ""],
    ],
    rows: 3,
    cols: 2,
  });

  assert.deepEqual(splitSheetRange("'Q1 Results'!A1:B22"), { sheet: "Q1 Results", range: "A1:B22" });
  assert.deepEqual(splitSheetRange("Sheet2!C3"), { sheet: "Sheet2", range: "C3" });
  assert.deepEqual(splitSheetRange("A1:B2", "Custom"), { sheet: "Custom", range: "A1:B2" });

  const tsv = parseTextForExcel("Student Name\tScore\nEmma\t85\nAverage\t=AVERAGE(B2:B2)\n");
  assert.equal(tsv.isTable, true);
  assert.equal(tsv.rows, 3);
  assert.equal(tsv.cols, 2);
  assert.deepEqual(tsv.matrix, [
    ["Student Name", "Score"],
    ["Emma", 85],
    ["Average", "=AVERAGE(B2:B2)"],
  ]);
  assert.equal(formatMatrixAsTsv(tsv.matrix), "Student Name\tScore\nEmma\t85\nAverage\t=AVERAGE(B2:B2)");
});

test("createOfficeHost in Excel writes 2D ranges, formulas, formatting, and parses TSV in insertText", async () => {
  const calls = [];
  function makeRange(sheetName, addr, rows = 1, cols = 1) {
    const borders = {};
    const rangeObj = {
      address: `${sheetName}!${addr}`,
      rowCount: rows,
      columnCount: cols,
      values: null,
      formulas: null,
      numberFormat: null,
      worksheet: { name: sheetName, load() {} },
      format: {
        font: {},
        fill: {},
        horizontalAlignment: "",
        verticalAlignment: "",
        wrapText: false,
        autofitColumns() {
          calls.push({ op: "autofitColumns", address: rangeObj.address });
        },
        autofitRows() {
          calls.push({ op: "autofitRows", address: rangeObj.address });
        },
        borders: {
          getItem(edge) {
            borders[edge] = borders[edge] ?? {};
            return borders[edge];
          },
        },
      },
      _borders: borders,
      load() {},
      getCell() {
        return rangeObj;
      },
      getResizedRange(deltaRows, deltaCols) {
        const endCol = String.fromCharCode(65 + deltaCols);
        const endRow = 1 + deltaRows;
        const resized = makeRange(sheetName, `A1:${endCol}${endRow}`, deltaRows + 1, deltaCols + 1);
        calls.push({ op: "resize", to: resized.address, target: resized });
        return resized;
      },
      clear(mode) {
        calls.push({ op: "clear", address: rangeObj.address, mode });
      },
    };
    return rangeObj;
  }

  let lastSheetRange = null;
  const fakeSheet = {
    name: "Sheet1",
    position: 0,
    visibility: "Visible",
    load() {},
    getUsedRangeOrNullObject() {
      return { isNullObject: false, address: "Sheet1!A1:B3", rowCount: 3, columnCount: 2, load() {} };
    },
    getRange(addr) {
      lastSheetRange = makeRange("Sheet1", addr, 2, 2);
      return lastSheetRange;
    },
    tables: {
      items: [],
      load() {},
      add(range, hasHeaders) {
        const table = { name: "ScoresTable", style: "", load() {} };
        calls.push({ op: "addTable", address: range.address, hasHeaders, table });
        return table;
      },
    },
  };

  const ExcelMock = {
    async run(fn) {
      const context = {
        workbook: {
          worksheets: {
            items: [fakeSheet],
            load() {},
            getActiveWorksheet: () => fakeSheet,
            getItem: () => fakeSheet,
            add: (name) => ({ name: name || "Sheet2", activate() {}, load() {} }),
          },
          getSelectedRange: () => makeRange("Sheet1", "A1", 1, 1),
        },
        async sync() {
          for (const entry of calls) {
            if (entry.op === "resize" && entry.target.formulas && !entry.target.values) {
              entry.target.values = entry.target.formulas.map((r) => r.map((v) => (String(v).startsWith("=") ? 88.5 : v)));
            }
          }
        },
      };
      return fn(context);
    },
  };

  const host = createOfficeHost({ context: { host: "Excel", document: {} }, CoercionType: { Text: "text" } }, { Excel: ExcelMock });
  assert.equal(host.kind, "excel");
  assert.equal(host.available, true);

  const info = await host.excelGetWorkbookInfo();
  assert.equal(info.activeSheet, "Sheet1");
  assert.equal(info.usedRange.address, "Sheet1!A1:B3");

  const written = await host.excelWriteRange({
    range: "A1",
    values: [
      ["Student Name", "Score"],
      ["Emma Johnson", 85],
      ["Liam Smith", 92],
      ["Average Score", "=AVERAGE(B2:B3)"],
    ],
  });
  assert.equal(written.address, "Sheet1!A1:B4");
  assert.equal(written.rows, 4);
  assert.equal(written.cols, 2);
  assert.equal(written.formulas[3][1], "=AVERAGE(B2:B3)");
  assert.equal(written.values[3][1], 88.5);

  const tsvWrite = await host.insertText("Name\tScore\nAda\t99\nAvg\t=AVERAGE(B2:B2)");
  assert.equal(tsvWrite.address, "Sheet1!A1:B3");
  assert.equal(tsvWrite.formulas[1][1], 99);
  assert.equal(tsvWrite.formulas[2][1], "=AVERAGE(B2:B2)");

  const fmt = await host.excelFormatRange({ range: "A1:B2", bold: true, fillColor: "#1F4E79", numberFormat: "0.0", borders: "thin" });
  assert.equal(fmt.ok, true);
  assert.deepEqual(lastSheetRange.numberFormat, [
    ["0.0", "0.0"],
    ["0.0", "0.0"],
  ]);
  assert.equal(lastSheetRange.format.font.bold, true);
  assert.equal(lastSheetRange._borders.EdgeTop.style, "Continuous");

  const tbl = await host.excelCreateTable({ range: "A1:B3", name: "Students", hasHeaders: true });
  assert.equal(tbl.ok, true);
  assert.equal(tbl.name, "Students");

  const runner = createToolRunner({ host });
  const toolRes = await runner({
    name: "excel_write_range",
    arguments: JSON.stringify({ range: "A1", values: [["A", "B"], [1, 2]] }),
  });
  assert.equal(toolRes.ok, true);
  assert.equal(JSON.parse(toolRes.content).address, "Sheet1!A1:B2");
});

test("runTurn prepends systemPrompt to API requests without mutating caller history", async (t) => {
  const stub = await startStub();
  t.after(() => stub.close());
  const result = await runTurn({
    client: clientFor(stub.url),
    model: "stub-small",
    messages: [{ role: "user", content: "make a table" }],
    systemPrompt: "You are running inside Microsoft Excel.",
  });
  assert.equal(stub.requests[0].body.messages[0].role, "system");
  assert.match(stub.requests[0].body.messages[0].content, /Microsoft Excel/);
  assert.equal(result.messages[0].role, "user");
});


// ─────────────────────────────── every host, every tool, in a prompt and in a call

test("the prompt says which app it is in, and what it may do there, for every host", () => {
  const excelOff = systemPromptFor({ toolsEnabled: false, allowWrites: false }, "excel");
  assert.match(excelOff, /running inside Microsoft Excel/);
  assert.match(excelOff, /Document tools are currently turned off in Settings/);

  const wordFull = systemPromptFor({ toolsEnabled: true, allowWrites: true }, "word");
  assert.match(wordFull, /running inside Microsoft Word/);
  assert.match(wordFull, /word_insert_table` whenever the user asks for a table/);

  const wordReadOnly = systemPromptFor({ toolsEnabled: true, allowWrites: false }, "word");
  assert.match(wordReadOnly, /read-only Word tools \(`read_selection`, `word_read_document`\)/);

  const wordOff = systemPromptFor({ toolsEnabled: false, allowWrites: false }, "word");
  assert.equal(wordOff, "You are an assistant running inside Microsoft Word via the llm-office task pane.", "with tools off there is nothing to add");

  assert.match(systemPromptFor({}, "powerpoint"), /running inside Microsoft PowerPoint/);
  assert.equal(systemPromptFor({}, "generic"), "", "a plain page is told nothing about a document");
  assert.equal(systemPromptFor({}, "none"), "");
});

test("what is offered in PowerPoint and in a plain page is the selection, and a write only if allowed", () => {
  assert.deepEqual(toolsFor({ toolsEnabled: true, allowWrites: false }, "powerpoint").map((tool) => tool.function.name), ["read_selection"]);
  assert.deepEqual(toolsFor({ toolsEnabled: true, allowWrites: true }, "powerpoint").map((tool) => tool.function.name), ["read_selection", "insert_text"]);
  assert.deepEqual(toolsFor({ toolsEnabled: true, allowWrites: true }, "none").map((tool) => tool.function.name), ["read_selection", "insert_text"]);
  assert.deepEqual(toolsFor({ toolsEnabled: false, allowWrites: true }, "excel"), [], "off is off, whatever the host");
});

test("every Excel and Word tool has a runner branch, and each one reaches the host", async () => {
  const reached = [];
  const host = {
    readSelection: async () => ({ text: "cells", address: "Sheet1!A1", sheet: "Sheet1", values: [["cells"]], formulas: [["cells"]] }),
    insertText: async (text) => {
      reached.push(["insertText", text]);
      return { ok: true };
    },
    excelGetWorkbookInfo: async () => {
      reached.push(["workbook"]);
      return { activeSheet: "Sheet1" };
    },
    excelReadRange: async (args) => {
      reached.push(["readRange", args.range, args.sheet]);
      return { address: "Sheet1!A1" };
    },
    excelWriteRange: async (args) => {
      reached.push(["writeRange", args.values.length, args.autoFit]);
      return { ok: true };
    },
    excelFormatRange: async (args) => {
      reached.push(["formatRange", args.bold]);
      return { ok: true };
    },
    excelCreateTable: async (args) => {
      reached.push(["createTable", args.range]);
      return { ok: true };
    },
    excelClearRange: async (args) => {
      reached.push(["clearRange", args.applyTo]);
      return { ok: true };
    },
    excelManageSheet: async (args) => {
      reached.push(["manageSheet", args.action]);
      return { ok: true };
    },
    wordReadDocument: async () => {
      reached.push(["readDocument"]);
      return { text: "words" };
    },
    wordInsertTable: async (args) => {
      reached.push(["insertTable", args.rows.length, args.location]);
      return { ok: true };
    },
  };
  const run = createToolRunner({ host });
  const call = (name, args = {}) => run({ name, arguments: JSON.stringify(args) });

  // insert_text: a host that answers with an address gets its answer passed through; one that
  // just says ok is answered with a count, because that is all there is to say.
  const inserted = await call("insert_text", { text: "hello" });
  assert.deepEqual(JSON.parse(inserted.content), { ok: true, inserted: 5 });
  assert.deepEqual(reached.at(-1), ["insertText", "hello"]);

  assert.match(JSON.parse((await call("excel_get_workbook_info")).content).activeSheet, /Sheet1/);
  await call("excel_read_range", { range: "A1:B2", sheet: "Sheet2" });
  assert.deepEqual(reached.at(-1), ["readRange", "A1:B2", "Sheet2"]);
  await call("excel_write_range", { range: "A1", values: [[1], [2]], autoFit: false });
  assert.deepEqual(reached.at(-1), ["writeRange", 2, false]);
  // `values` has two other names, because a model will use the one it read in the description.
  await call("excel_write_range", { data: [[1]] });
  assert.deepEqual(reached.at(-1), ["writeRange", 1, undefined]);
  await call("excel_write_range", { rows: [[1], [2], [3]] });
  assert.deepEqual(reached.at(-1), ["writeRange", 3, undefined]);
  const noValues = await call("excel_write_range", { range: "A1" });
  assert.equal(noValues.ok, false);
  assert.match(noValues.content, /values must be a non-empty 2D array/);
  const emptyValues = await call("excel_write_range", { values: [] });
  assert.equal(emptyValues.ok, false);

  await call("excel_format_range", { range: "A1", bold: true });
  assert.deepEqual(reached.at(-1), ["formatRange", true]);
  await call("excel_create_table", { range: "A1:B2" });
  assert.deepEqual(reached.at(-1), ["createTable", "A1:B2"]);
  await call("excel_clear_range", { applyTo: "All" });
  assert.deepEqual(reached.at(-1), ["clearRange", "All"]);
  await call("excel_manage_sheet", { action: "add", name: "Sheet2" });
  assert.deepEqual(reached.at(-1), ["manageSheet", "add"]);

  await call("word_read_document");
  assert.deepEqual(reached.at(-1), ["readDocument"]);
  await call("word_insert_table", { rows: [["a", "b"]], location: "End" });
  assert.deepEqual(reached.at(-1), ["insertTable", 1, "End"]);
  await call("word_insert_table", { values: [["a"]] });
  assert.deepEqual(reached.at(-1), ["insertTable", 1, undefined], "`values` is accepted for `rows`");
  const noRows = await call("word_insert_table", {});
  assert.equal(noRows.ok, false);
  assert.match(noRows.content, /rows must be a non-empty 2D array/);
});

test("a tool that throws in the host is a failure the model can read, not a broken turn", async () => {
  const run = createToolRunner({
    host: {
      excelReadRange: () => {
        throw new Error("the workbook is being edited by someone else");
      },
    },
  });
  const result = await run({ name: "excel_read_range", arguments: "{}" });
  assert.equal(result.ok, false);
  assert.equal(result.content, "error: the workbook is being edited by someone else");
});

test("a selection that comes with a range is sent with its address and cells", async () => {
  const run = createToolRunner({
    host: {
      readSelection: async () => ({ text: "a\tb", sheet: "Sheet1", address: "Sheet1!A1:B1", values: [["a", "b"]], formulas: [["a", "b"]], truncated: true }),
    },
  });
  const result = await run({ name: "read_selection", arguments: "{}" });
  const payload = JSON.parse(result.content);
  assert.equal(payload.selection, "a\tb");
  assert.equal(payload.address, "Sheet1!A1:B1", "the model is told which cells it is looking at");
  assert.deepEqual(payload.values, [["a", "b"]]);
  assert.equal(payload.truncated, true, "a truncated read says so even when the text was short");
});

test("thinking and a mid-stream error are both reported to the person, and an error ends the turn", async (t) => {
  const thinking = await startStub({
    chat: () => ({ frames: [frame({ choices: [{ index: 0, delta: { reasoning_content: "weighing it up" } }] }), textChunk("done", { finish_reason: "stop" }), DONE] }),
  });
  t.after(() => thinking.close());
  const seen = [];
  const result = await runTurn({
    client: clientFor(thinking.url),
    model: "stub-small",
    messages: [{ role: "user", content: "hi" }],
    onEvent: (event) => seen.push(event.type),
  });
  assert.deepEqual(seen, ["thinking", "text", "finish"], "the thinking is passed on before the words");
  assert.equal(result.text, "done");

  const broken = await startStub({ chat: () => ({ frames: [textChunk("half"), frame({ error: { message: "the model was unloaded", code: 503 } }), DONE] }) });
  t.after(() => broken.close());
  const failure = await runTurn({
    client: clientFor(broken.url),
    model: "stub-small",
    messages: [{ role: "user", content: "hi" }],
    onEvent: () => {},
  }).then(
    () => null,
    (error) => error,
  );
  assert.ok(failure, "a stream that carries an error is not a turn that succeeded");
  assert.equal(failure.message, "the model was unloaded");
  assert.equal(failure.status, 503);
  assert.equal(failure.code, "UPSTREAM");
});

test("a tool call is read in either shape a client sends it, and refused when it says nothing", async () => {
  const host = {
    readSelection: async () => ({}),
    insertText: async (text) => ({ ok: true, address: "Sheet1!A1", inserted: text.length }),
  };
  const run = createToolRunner({ host });

  // The OpenAI shape: a `function` inside the call, not fields beside `name`.
  const nested = await run({ function: { name: "read_selection", arguments: "" } });
  assert.equal(nested.ok, true);
  assert.deepEqual(JSON.parse(nested.content), { selection: "", truncated: false }, "a selection with no text is an empty selection");

  // A call with no name and no arguments at all.
  const empty = await run({});
  assert.deepEqual(empty, { ok: false, content: "error: no tool named " });

  // insert_text with no text, empty arguments, and arguments that are not a JSON object.
  assert.equal((await run({ name: "insert_text", arguments: "" })).content, "error: text is required");
  assert.equal((await run({ name: "insert_text", arguments: 42 })).content, "error: the arguments for insert_text must be a JSON object");
  assert.equal((await run({ name: "insert_text", arguments: "{}" })).content, "error: text is required");

  // A host that answers with an address is passed straight through: it knows where it wrote.
  const wrote = await run({ name: "insert_text", arguments: '{"text":"x"}' });
  assert.deepEqual(JSON.parse(wrote.content), { ok: true, address: "Sheet1!A1", inserted: 1 });

  // Something that is not an Error at all is still a sentence the model can read.
  const rude = createToolRunner({
    host: {
      excelReadRange: () => {
        throw "the sheet is busy";
      },
    },
  });
  assert.deepEqual(await rude({ name: "excel_read_range", arguments: "{}" }), { ok: false, content: "error: the sheet is busy" });
});

test("a tool call that arrives without an id or arguments still becomes one the server accepts", () => {
  // The assembly is by index, and a server that sends neither an id nor any arguments is one a
  // proxy produced; both get a value rather than `undefined` in a request body.
  const calls = collectToolCalls(
    new Map([
      [0, { name: "read_selection" }],
      [1, { id: "call_1", name: "insert_text", arguments: '{"text":"x"}' }],
      [2, { name: "" }],
      [3, { arguments: '{"text":"x"}' }],
    ]),
  );
  assert.deepEqual(calls, [
    { index: 0, id: "call_0", type: "function", function: { name: "read_selection", arguments: "{}" } },
    { index: 1, id: "call_1", type: "function", function: { name: "insert_text", arguments: '{"text":"x"}' } },
  ]);
});

test("the Excel prompt for a pane that may write says how to write, in full", () => {
  const full = systemPromptFor({ toolsEnabled: true, allowWrites: true }, "excel");
  assert.match(full, /You have full Excel tools to inspect and edit the open workbook directly/);
  assert.match(full, /excel_write_range`, passing `values` as a 2D array of rows/);
  assert.match(full, /Pass numbers as JSON numbers/);
  assert.match(full, /excel_create_table` when an Excel Table is appropriate/);
});

test("an upstream error with no status is a turn that failed at status zero", async (t) => {
  const stub = await startStub({ chat: () => ({ frames: [frame({ error: { message: "the model fell over" } }), DONE] }) });
  t.after(() => stub.close());
  const failure = await runTurn({ client: clientFor(stub.url), model: "stub-small", messages: [{ role: "user", content: "hi" }] }).then(
    () => null,
    (error) => error,
  );
  assert.equal(failure.message, "the model fell over");
  assert.equal(failure.status, 0, "no status was given, so none is claimed");
  assert.equal(failure.code, "UPSTREAM");
});
