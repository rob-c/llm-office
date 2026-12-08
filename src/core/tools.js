// Tool calling over the active Office document: the model is offered host-appropriate
// functions, streamed `tool_calls` are assembled, run here, and their results go back as
// `role: "tool"` messages for another round.
//
// Everything touches the document through a `host` object supplied by the caller, so the
// loop can be tested without Office and the pane substitutes the real Office adapter
// (ui/office-host.js) when Excel, Word or PowerPoint is open.
//
// Writes are offered only when the person allowed writes in the settings. Without that,
// no write tool is sent to the server: a model cannot call a function it was never told about.

import { chatPayload } from "./client.js";
import { streamEvents } from "./sse.js";

/** How much of a selection is sent to the model, in characters. */
export const MAX_SELECTION_CHARS = 4000;

export const READ_SELECTION_TOOL = {
  type: "function",
  function: {
    name: "read_selection",
    description:
      "Read what the user has selected in the Office document. Returns the selected text (and in Excel, the range address, values and formulas), up to 4000 characters. Use this when the user asks about 'this', 'the selection' or 'what I highlighted'.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
  },
};

export const INSERT_TEXT_TOOL = {
  type: "function",
  function: {
    name: "insert_text",
    description:
      "Replace the user's current selection with text, or insert the text at the cursor when nothing is selected. Use it only when the user asked for something to be written into the document.",
    parameters: {
      type: "object",
      properties: { text: { type: "string", description: "The exact text to put into the document. Plain text, not Markdown." } },
      required: ["text"],
      additionalProperties: false,
    },
  },
};

// ───────────────────────────────────────────────────────────────────── Excel tools

export const EXCEL_GET_WORKBOOK_INFO_TOOL = {
  type: "function",
  function: {
    name: "excel_get_workbook_info",
    description:
      "Inspect the open Excel workbook: active sheet name, all sheet names, active sheet used range address and dimensions, current selection address, and existing Excel tables.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
  },
};

export const EXCEL_READ_RANGE_TOOL = {
  type: "function",
  function: {
    name: "excel_read_range",
    description:
      "Read cell values and formulas from an Excel range (e.g. 'A1:D25' or 'Sheet2!A1:C10'). Omit range to read the current selection.",
    parameters: {
      type: "object",
      properties: {
        range: { type: "string", description: "A1-style range address (e.g. 'A1:B22'). Omit to read the active selection." },
        sheet: { type: "string", description: "Optional worksheet name. Defaults to the active sheet." },
      },
      additionalProperties: false,
    },
  },
};

export const EXCEL_WRITE_RANGE_TOOL = {
  type: "function",
  function: {
    name: "excel_write_range",
    description:
      "Write a 2D array of rows and columns into Excel cells starting at the given top-left cell or range (e.g. 'A1' or 'A1:B22'). Pass numbers as JSON numbers and Excel formulas as strings starting with '=' (e.g. '=AVERAGE(B2:B21)'). Automatically sizes the destination range to match `values` and auto-fits column widths.",
    parameters: {
      type: "object",
      properties: {
        range: { type: "string", description: "Top-left cell or range address (e.g. 'A1' or 'A1:B22'). Omit to write starting at the current selection." },
        values: {
          type: "array",
          description: "2D array of rows, where each row is an array of cell values (strings, numbers, booleans, or formulas starting with '=').",
          items: { type: "array", items: {} },
        },
        sheet: { type: "string", description: "Optional worksheet name. Defaults to the active sheet." },
        autoFit: { type: "boolean", description: "Whether to auto-fit column widths after writing (default true)." },
      },
      required: ["values"],
      additionalProperties: false,
    },
  },
};

export const EXCEL_FORMAT_RANGE_TOOL = {
  type: "function",
  function: {
    name: "excel_format_range",
    description:
      "Format an Excel range: bold/italic font, font size/color, background fill color, number format (e.g. '0.0', '$#,##0.00', '0.0%'), alignment, borders, wrap text, or auto-fit.",
    parameters: {
      type: "object",
      properties: {
        range: { type: "string", description: "A1-style range address (e.g. 'A1:B1' or 'B2:B22'). Omit to format the current selection." },
        sheet: { type: "string", description: "Optional worksheet name. Defaults to the active sheet." },
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        fontSize: { type: "number" },
        fontColor: { type: "string", description: "Hex color such as '#FFFFFF' or '#1F2937'." },
        fillColor: { type: "string", description: "Hex background color such as '#1F4E79' or '#EEF2FF'." },
        numberFormat: { type: "string", description: "Excel number format string such as '0.0', '#,##0', '$#,##0.00', '0.0%'." },
        horizontalAlignment: { type: "string", enum: ["General", "Left", "Center", "Right"] },
        wrapText: { type: "boolean" },
        borders: { type: "string", enum: ["thin", "none"], description: "Apply thin borders around and inside the range, or remove borders." },
        autoFit: { type: "boolean", description: "Auto-fit column widths and row heights." },
      },
      additionalProperties: false,
    },
  },
};

export const EXCEL_CREATE_TABLE_TOOL = {
  type: "function",
  function: {
    name: "excel_create_table",
    description: "Convert an existing Excel range into a structured Excel Table with headers and filter dropdowns.",
    parameters: {
      type: "object",
      properties: {
        range: { type: "string", description: "A1-style range address of the table (e.g. 'A1:B21')." },
        sheet: { type: "string", description: "Optional worksheet name. Defaults to the active sheet." },
        name: { type: "string", description: "Optional table name (letters, numbers, underscores; no spaces)." },
        hasHeaders: { type: "boolean", description: "Whether the first row contains column headers (default true)." },
        style: { type: "string", description: "Optional Excel table style name, e.g. 'TableStyleMedium2'." },
      },
      required: ["range"],
      additionalProperties: false,
    },
  },
};

export const EXCEL_CLEAR_RANGE_TOOL = {
  type: "function",
  function: {
    name: "excel_clear_range",
    description: "Clear contents, formatting, or both from an Excel range.",
    parameters: {
      type: "object",
      properties: {
        range: { type: "string", description: "A1-style range address (e.g. 'A1' or 'A1:D25'). Omit to clear the current selection." },
        sheet: { type: "string", description: "Optional worksheet name. Defaults to the active sheet." },
        applyTo: { type: "string", enum: ["Contents", "Formats", "All"], description: "What to clear (default 'Contents')." },
      },
      additionalProperties: false,
    },
  },
};

export const EXCEL_MANAGE_SHEET_TOOL = {
  type: "function",
  function: {
    name: "excel_manage_sheet",
    description: "Add, activate, rename, or delete a worksheet in the open Excel workbook.",
    parameters: {
      type: "object",
      properties: {
        action: { type: "string", enum: ["add", "activate", "rename", "delete"] },
        name: { type: "string", description: "Target sheet name (or new sheet name when action is 'add')." },
        newName: { type: "string", description: "New sheet name when action is 'rename'." },
      },
      required: ["action"],
      additionalProperties: false,
    },
  },
};

// ────────────────────────────────────────────────────────────────────── Word tools

export const WORD_READ_DOCUMENT_TOOL = {
  type: "function",
  function: {
    name: "word_read_document",
    description: "Read the body text (up to 8000 characters), paragraph count, and table count of the open Word document.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
  },
};

export const WORD_INSERT_TABLE_TOOL = {
  type: "function",
  function: {
    name: "word_insert_table",
    description: "Insert a real Word table with rows and columns at the current selection, start, or end of the document.",
    parameters: {
      type: "object",
      properties: {
        rows: {
          type: "array",
          description: "2D array of table rows, where each row is an array of cell strings.",
          items: { type: "array", items: { type: "string" } },
        },
        location: { type: "string", enum: ["Selection", "End", "Start"], description: "Where to insert the table (default 'Selection')." },
      },
      required: ["rows"],
      additionalProperties: false,
    },
  },
};

const EXCEL_READ_TOOLS = [EXCEL_GET_WORKBOOK_INFO_TOOL, EXCEL_READ_RANGE_TOOL, READ_SELECTION_TOOL];
const EXCEL_WRITE_TOOLS = [
  EXCEL_WRITE_RANGE_TOOL,
  EXCEL_FORMAT_RANGE_TOOL,
  EXCEL_CREATE_TABLE_TOOL,
  EXCEL_CLEAR_RANGE_TOOL,
  EXCEL_MANAGE_SHEET_TOOL,
];

const WORD_READ_TOOLS = [READ_SELECTION_TOOL, WORD_READ_DOCUMENT_TOOL];
const WORD_WRITE_TOOLS = [INSERT_TEXT_TOOL, WORD_INSERT_TABLE_TOOL];

/** The tools to offer for a settings object and detected Office host kind. */
export function toolsFor(settings, hostKind = "generic") {
  if (!settings?.toolsEnabled) return [];
  if (hostKind === "excel") {
    return settings.allowWrites ? [...EXCEL_READ_TOOLS, ...EXCEL_WRITE_TOOLS] : [...EXCEL_READ_TOOLS];
  }
  if (hostKind === "word") {
    return settings.allowWrites ? [...WORD_READ_TOOLS, ...WORD_WRITE_TOOLS] : [...WORD_READ_TOOLS];
  }
  return settings.allowWrites ? [READ_SELECTION_TOOL, INSERT_TEXT_TOOL] : [READ_SELECTION_TOOL];
}

/** A concise, host-aware system prompt so the model knows which Office app it is in and how to edit it. */
export function systemPromptFor(settings, hostKind = "generic") {
  if (hostKind === "excel") {
    const lines = [
      "You are an assistant running inside Microsoft Excel via the llm-office task pane.",
    ];
    if (!settings?.toolsEnabled) {
      lines.push("Document tools are currently turned off in Settings. If the user asks you to read or edit the workbook, let them know they can enable document tools in Settings.");
    } else if (!settings?.allowWrites) {
      lines.push(
        "You have read-only Excel tools (`excel_get_workbook_info`, `excel_read_range`, `read_selection`). Use them to inspect the sheet before answering.",
        "Editing is currently disabled in Settings. If the user asks you to modify the workbook, tell them they can enable editing in Settings.",
      );
    } else {
      lines.push(
        "You have full Excel tools to inspect and edit the open workbook directly.",
        "- Use `excel_get_workbook_info` and `excel_read_range` to check what is on the sheet before editing or verifying your work.",
        "- Always write tables, rows, columns, and formulas with `excel_write_range`, passing `values` as a 2D array of rows (e.g. `[[\"Student Name\", \"Score\"], [\"Emma Johnson\", 85], [\"Average Score\", \"=AVERAGE(B2:B21)\"]]`). Never put a multi-cell table into a single cell.",
        "- Pass numbers as JSON numbers (not quoted strings) and Excel formulas as strings starting with `=` so Excel evaluates them live.",
        "- Use `excel_format_range` for bold headers, colors, number formats, borders, and auto-fit; use `excel_create_table` when an Excel Table is appropriate; use `excel_clear_range` to clear old content when replacing it.",
      );
    }
    return lines.join("\n");
  }
  if (hostKind === "word") {
    const lines = ["You are an assistant running inside Microsoft Word via the llm-office task pane."];
    if (settings?.toolsEnabled && settings?.allowWrites) {
      lines.push("Use `word_read_document` and `read_selection` to read, `insert_text` for text, and `word_insert_table` whenever the user asks for a table.");
    } else if (settings?.toolsEnabled) {
      lines.push("You have read-only Word tools (`read_selection`, `word_read_document`). Editing is currently disabled in Settings.");
    }
    return lines.join("\n");
  }
  if (hostKind === "powerpoint") {
    return "You are an assistant running inside Microsoft PowerPoint via the llm-office task pane.";
  }
  return "";
}

/**
 * Run one tool call. The result always comes back as a string, because that is what the
 * `role: "tool"` message carries — including when the tool failed, which the model needs
 * to see in order to say something useful instead of pretending it worked.
 */
export function createToolRunner({ host } = {}) {
  return async function run(call) {
    const name = call?.name ?? call?.function?.name ?? "";
    const rawArgs = call?.arguments ?? call?.function?.arguments ?? "{}";
    let args = {};
    if (rawArgs && typeof rawArgs === "object" && !Array.isArray(rawArgs)) {
      args = rawArgs;
    } else if (typeof rawArgs === "string") {
      try {
        const parsed = rawArgs.trim() ? JSON.parse(rawArgs) : {};
        if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
          return { ok: false, content: `error: the arguments for ${name} must be a JSON object` };
        }
        args = parsed;
      } catch {
        return { ok: false, content: `error: the arguments for ${name} were not valid JSON` };
      }
    } else {
      return { ok: false, content: `error: the arguments for ${name} must be a JSON object` };
    }
    try {
      if (name === "read_selection") {
        const selection = await host.readSelection();
        const text = String(selection?.text ?? "");
        const cut = text.length > MAX_SELECTION_CHARS ? `${text.slice(0, MAX_SELECTION_CHARS)}\n…(truncated)` : text;
        const payload = { selection: cut, truncated: text.length > MAX_SELECTION_CHARS || Boolean(selection?.truncated) };
        if (selection?.address) {
          payload.sheet = selection.sheet;
          payload.address = selection.address;
          payload.values = selection.values;
          payload.formulas = selection.formulas;
        }
        return { ok: true, content: JSON.stringify(payload) };
      }
      if (name === "insert_text") {
        const text = String(args.text ?? "");
        if (!text) return { ok: false, content: "error: text is required" };
        const result = await host.insertText(text);
        if (result && result.address) return { ok: true, content: JSON.stringify(result) };
        return { ok: true, content: JSON.stringify({ ok: true, inserted: text.length }) };
      }
      if (name === "excel_get_workbook_info") {
        return { ok: true, content: JSON.stringify(await host.excelGetWorkbookInfo()) };
      }
      if (name === "excel_read_range") {
        return { ok: true, content: JSON.stringify(await host.excelReadRange({ range: args.range, sheet: args.sheet })) };
      }
      if (name === "excel_write_range") {
        const values = args.values ?? args.data ?? args.rows;
        if (!Array.isArray(values) || !values.length) return { ok: false, content: "error: values must be a non-empty 2D array of rows" };
        return {
          ok: true,
          content: JSON.stringify(await host.excelWriteRange({ range: args.range, values, sheet: args.sheet, autoFit: args.autoFit })),
        };
      }
      if (name === "excel_format_range") {
        return { ok: true, content: JSON.stringify(await host.excelFormatRange(args)) };
      }
      if (name === "excel_create_table") {
        return { ok: true, content: JSON.stringify(await host.excelCreateTable(args)) };
      }
      if (name === "excel_clear_range") {
        return { ok: true, content: JSON.stringify(await host.excelClearRange(args)) };
      }
      if (name === "excel_manage_sheet") {
        return { ok: true, content: JSON.stringify(await host.excelManageSheet(args)) };
      }
      if (name === "word_read_document") {
        return { ok: true, content: JSON.stringify(await host.wordReadDocument()) };
      }
      if (name === "word_insert_table") {
        const rows = args.rows ?? args.values;
        if (!Array.isArray(rows) || !rows.length) return { ok: false, content: "error: rows must be a non-empty 2D array" };
        return { ok: true, content: JSON.stringify(await host.wordInsertTable({ rows, location: args.location })) };
      }
      return { ok: false, content: `error: no tool named ${name}` };
    } catch (error) {
      return { ok: false, content: `error: ${String(error?.message ?? error)}` };
    }
  };
}

/** Assemble the streamed `tool_calls` deltas: name and id arrive once, arguments in pieces. */
export function collectToolCalls(accumulator) {
  return [...accumulator.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([index, call]) => ({
      index,
      id: call.id || `call_${index}`,
      type: "function",
      function: { name: call.name ?? "", arguments: call.arguments || "{}" },
    }))
    .filter((call) => call.function.name);
}

/**
 * One user turn, including however many tool rounds it takes.
 *
 * @param {object} o
 * @param {object} o.client      createLlmClient() result
 * @param {string} o.model       the model id to call
 * @param {object[]} o.messages  the conversation so far, oldest first
 * @param {object[]} [o.tools]   tools to offer (toolsFor(settings, host.kind))
 * @param {Function} [o.runner]  createToolRunner() result; without one, tools are not offered
 * @param {string} [o.systemPrompt] optional host-aware system prompt prepended to API requests
 * @param {number} [o.maxRounds] how many tool rounds before the loop stops asking
 * @param {Function} [o.onEvent] called with every stream event, for the pane to draw
 * @param {AbortSignal} [o.signal]
 */
export async function runTurn({
  client,
  model,
  messages,
  tools = [],
  runner = null,
  systemPrompt = "",
  maxRounds = 8,
  onEvent = () => {},
  signal = null,
} = {}) {
  const offered = runner ? tools : [];
  const conversation = messages.map((message) => ({ ...message }));
  const calls = [];
  let text = "";
  let rounds = 0;

  for (let round = 1; round <= Math.max(1, maxRounds); round += 1) {
    if (signal?.aborted) throw signal.reason ?? new DOMException("The operation was aborted.", "AbortError");
    rounds = round;
    const outbound =
      systemPrompt && conversation[0]?.role !== "system"
        ? [{ role: "system", content: systemPrompt }, ...conversation]
        : conversation;
    const res = await client.chat(chatPayload({ model, messages: outbound, tools: offered }), { signal });
    let roundText = "";
    let roundHasText = false;
    const accumulator = new Map();
    let failure = null;

    for await (const event of streamEvents(res)) {
      if (event.type === "text") {
        if (text && !roundHasText) text += "\n\n";
        roundHasText = true;
        roundText += event.text;
        text += event.text;
        onEvent(event);
      } else if (event.type === "thinking") {
        onEvent(event);
      } else if (event.type === "tool_call_delta") {
        const entry = accumulator.get(event.index) ?? { id: "", name: "", arguments: "" };
        if (event.id) entry.id = event.id;
        if (event.name) entry.name = event.name;
        // core/sse.js always sets `args` on a tool_call_delta, empty when the server sent none.
        entry.arguments += event.args;
        accumulator.set(event.index, entry);
      } else if (event.type === "finish") {
        onEvent(event);
      } else if (event.type === "error") {
        failure = event;
        onEvent(event);
      }
    }

    if (failure) {
      // core/sse.js gives an error event a message, falling back to "upstream error" when the
      // server sent none of its own, so there is always one to throw with.
      throw Object.assign(new Error(failure.message), {
        status: failure.status ?? 0,
        code: "UPSTREAM",
      });
    }

    const toolCalls = collectToolCalls(accumulator);
    if (!toolCalls.length || !runner) break;

    calls.push(...toolCalls);
    conversation.push({
      role: "assistant",
      content: roundText || null,
      tool_calls: toolCalls.map((call) => ({ id: call.id, type: "function", function: call.function })),
    });

    for (const call of toolCalls) {
      if (signal?.aborted) throw signal.reason ?? new DOMException("The operation was aborted.", "AbortError");
      onEvent({ type: "tool_start", name: call.function.name, id: call.id });
      const result = await runner({ name: call.function.name, arguments: call.function.arguments, id: call.id });
      onEvent({ type: "tool_result", name: call.function.name, id: call.id, ok: result.ok, content: result.content });
      conversation.push({ role: "tool", tool_call_id: call.id, content: result.content });
    }
  }

  return { messages: conversation, text, toolCalls: calls, rounds };
}
