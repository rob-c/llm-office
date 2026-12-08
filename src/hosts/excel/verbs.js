// The Excel verbs of the action catalogue (core/verbs.js says what an entry is).
//
// Kept beside the adapter that implements them, and loaded with it: a pane runs in one
// host, so it reads one host's verbs. Anything that needs the whole catalogue — the MCP
// relay, the scripts, the tests — imports core/catalogue.js.

import { def, RISK, S, clip, grid } from "../../core/verbs.js";
import { looksLikeFormula, parseRange } from "../../core/a1.js";

const isFalse = (v) => v === false || v === 0 || (typeof v === "string" && /^(?:false|no|0)$/i.test(v.trim()));
const isTrue = (v) => v === true || v === 1 || (typeof v === "string" && /^(?:true|yes|1)$/i.test(v.trim()));
const safeGrid = (values) => (Array.isArray(values) && values.length === 0 ? "0×0" : grid(values));
const spanCount = (address, axis) => {
  if (!address) return 1;
  try {
    const p = parseRange(address);
    return axis === "rows" ? p.end.row - p.start.row + 1 : p.end.col - p.start.col + 1;
  } catch {
    return 1;
  }
};

// ─────────────────────────────────────────────────────────────── Excel · reads

def("excel", "list_sheets", {
  risk: RISK.READ,
  description: "List worksheets with the used range of each. Call this first when you do not know the workbook's shape.",
  parameters: {},
  preview: () => "Read the sheet list",
});

def("excel", "read_range", {
  risk: RISK.READ,
  description:
    "Read values (and formulas where they differ) of a range. Read narrowly: a few hundred cells is usually enough.",
  parameters: {
    sheet: S.sheet,
    address: S.address,
    include_formulas: { type: "boolean", description: "Also return formulas. Default true." },
  },
  preview: (a) => `Read ${a.address ?? "used range"}${a.sheet ? ` on ${a.sheet}` : ""}`,
});

def("excel", "read_format", {
  risk: RISK.READ,
  description: "Read the formatting of a range (bold, italic, number format, fill, font colour).",
  parameters: { sheet: S.sheet, address: { ...S.address, description: "Required." } },
  required: ["address"],
  preview: (a) => `Read formatting of ${a.address}`,
});

def("excel", "get_selection", {
  risk: RISK.READ,
  description: "The range the user currently has selected, with its contents. Use when the user says 'this' or 'the selected cells'.",
  parameters: {},
  preview: () => "Read the selection",
});

def("excel", "read_table", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.3" },
  description: "Read a table's headers and rows.",
  parameters: {
    sheet: S.sheet,
    table: { type: "string", description: "Table name." },
    max_rows: { type: "integer", description: "Default 100." },
  },
  required: ["table"],
  preview: (a) => `Read table ${a.table}`,
});

def("excel", "list_tables", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.3" },
  description: "List the tables in a sheet (or the whole workbook).",
  parameters: { sheet: S.sheet },
  preview: () => "List tables",
});

def("excel", "list_charts", {
  risk: RISK.READ,
  description: "List the charts in a sheet.",
  parameters: { sheet: S.sheet },
  preview: () => "List charts",
});

def("excel", "list_named_ranges", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.4" },
  description: "List defined names and the ranges they point at.",
  parameters: {},
  preview: () => "List named ranges",
});

def("excel", "list_comments", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.10" },
  description: "List cell comments with author and replies.",
  parameters: { sheet: S.sheet },
  preview: () => "Read comments",
});

def("excel", "search", {
  risk: RISK.READ,
  description: "Find cells whose value or formula contains a string.",
  parameters: {
    query: { type: "string" },
    sheet: S.sheet,
    max: { type: "integer", description: "Default 50." },
  },
  required: ["query"],
  preview: (a) => `Search for “${clip(a.query, 30)}”`,
});

def("excel", "capture_range", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.7" },
  description:
    "Render a range as an image so you can see what it looks like. Use it to check a formatting change you just made. Large captures are downscaled locally in the pane to at most 1024 px wide; keep the range focused so text stays legible.",
  parameters: {
    sheet: S.sheet,
    address: S.address,
    width: { type: "integer", description: "Optional maximum pixel width (downscaled locally in the pane, default 1024)." },
  },
  preview: (a) => `Look at ${a.sheet ? `${a.sheet}!` : ""}${a.address ?? "the used range"}`,
});

def("excel", "read_workbook_stats", {
  risk: RISK.READ,
  description: "Counts of used cells, formulas, tables, charts and sheets. Use before a large job to judge cost.",
  parameters: {},
  preview: () => "Read workbook statistics",
});

def("excel", "evaluate", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.3" },
  description:
    "Evaluate a formula without writing it to the sheet (computed on a scratch sheet that is then removed). Use to check a calculation before proposing it. References with no sheet name (B2:B33) are read from `sheet`, or from the active sheet when `sheet` is not given.",
  parameters: {
    formula: { type: "string", description: "Formula beginning with '='." },
    sheet: { type: "string", description: "Sheet that references without a sheet name point at. Default: the active sheet." },
  },
  required: ["formula"],
  preview: (a) => `Evaluate ${clip(a.formula, 40)}`,
});

// ────────────────────────────────────────────────────────────── Excel · writes

def("excel", "write_range", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description:
    "Write a 2-D array of values into a range starting at the top-left of the address. A string that reads as a formula — =SUM(B3:B10), =AVERAGE(B2:B9), =B14-B4 — is written as a real formula, so a total calculates instead of showing '=SUM(B3:B10)'. Any other text starting with \"=\" (\"= see the note\") is written as text, and as_text: true puts every value in as text. The result names the cells that became formulas, any cell kept as text, and any column too narrow to show its numbers.",
  parameters: {
    sheet: { ...S.sheet, description: "Required for writes." },
    address: { ...S.address, description: "Top-left anchor or exact range." },
    values: S.values,
    as_formulas: { type: "boolean", description: "Write every value as an Excel formula." },
    as_text: { type: "boolean", description: "Write every value as text, including one that reads as a formula." },
  },
  required: ["address", "values"],
  preview: (a) => {
    const asFormulas = isTrue(a.as_formulas);
    const asText = isTrue(a.as_text);
    const cells = asFormulas ? [] : (Array.isArray(a.values) ? a.values : []).flat();
    const equal = cells.filter((v) => typeof v === "string" && v.startsWith("=")).length;
    const formulas = asText ? 0 : cells.filter((v) => looksLikeFormula(v)).length;
    const text = equal - formulas;
    return `Write ${safeGrid(a.values)} to ${a.sheet ? `${a.sheet}!` : ""}${a.address}${asFormulas ? " as formulas" : ""}${formulas ? ` (${formulas} of them as formulas)` : ""}${text ? ` (${text} starting with “=” kept as text, not formulas)` : ""}`;
  },
});

def("excel", "write_formulas", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Write formulas into a range (each cell a formula string starting with '=').",
  parameters: {
    sheet: { ...S.sheet, description: "Required for writes." },
    address: S.address,
    formulas: {
      type: "array",
      description: "Rows of formula strings, a 2-D array: [[\"=A1*2\"],[\"=A2*2\"]].",
      items: { type: "array", description: "One row of formulas, left to right.", items: { type: "string" } },
    },
  },
  required: ["address", "formulas"],
  preview: (a) => `Write ${safeGrid(a.formulas)} formula block to ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "append_rows", {
  risk: RISK.ADDITIVE,
  reversible: true,
  description: "Append rows below the used range of a sheet (or below a table). Never overwrites.",
  parameters: {
    sheet: { ...S.sheet, description: "Required." },
    values: S.values,
    table: { type: "string", description: "Append inside this table instead of the sheet." },
  },
  required: ["sheet", "values"],
  preview: (a) => `Append ${safeGrid(a.values)} to ${a.table ? `table ${a.table}` : a.sheet}`,
});

def("excel", "fill_down", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.9" },
  description: "Fill a range downwards from its first row (the classic 'copy this formula down').",
  parameters: {
    sheet: { ...S.sheet, description: "Required." },
    address: { ...S.address, description: "The whole block, including the source row." },
  },
  required: ["sheet", "address"],
  preview: (a) => `Fill ${a.sheet}!${a.address} down from its first row`,
});

def("excel", "append_columns", {
  risk: RISK.ADDITIVE,
  reversible: true,
  description: "Append columns to the right of a sheet's used range. Never overwrites.",
  parameters: {
    sheet: { ...S.sheet, description: "Required." },
    values: {
      type: "array",
      description: "Rows of cells; the block is placed after the last used column.",
      items: { type: "array", items: {} },
    },
    headers: { type: "array", items: { type: "string" }, description: "Optional header row." },
  },
  required: ["sheet", "values"],
  preview: (a) => `Append ${safeGrid(a.values)} to the right of ${a.sheet}`,
});

def("excel", "move_range", {
  risk: RISK.STRUCTURAL,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.9" },
  description: "Move a range's values and formulas to another range, clearing the source.",
  parameters: {
    sheet: { ...S.sheet, description: "Source sheet." },
    source: { type: "string" },
    dest_sheet: { type: "string" },
    dest: { type: "string" },
  },
  required: ["source", "dest"],
  preview: (a) => `Move ${a.source} → ${a.dest}`,
});

def("excel", "clear_range", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  description: "Clear contents, formats or both from a range. Cannot be undone.",
  parameters: {
    sheet: { ...S.sheet, description: "Required." },
    address: { ...S.address, description: "Required." },
    clear_type: { type: "string", enum: ["contents", "formats", "all"] },
  },
  required: ["sheet", "address"],
  preview: (a) => `Clear ${a.clear_type ?? "contents"} of ${a.sheet}!${a.address}`,
});

def("excel", "copy_range", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.9" },
  description: "Copy a range to another range (values and formulas).",
  parameters: {
    sheet: { ...S.sheet, description: "Source sheet." },
    source: { type: "string" },
    dest_sheet: { type: "string" },
    dest: { type: "string" },
  },
  required: ["source", "dest"],
  preview: (a) => `Copy ${a.source} → ${a.dest}`,
});

def("excel", "format_range", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Apply formatting (bold, italic, number format, fill, font colour, wrap, alignment) to a range. Needs approval.",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Required." },
    bold: { type: "boolean" },
    italic: { type: "boolean" },
    font_size: { type: "number", description: "Font size in points (1–96)." },
    number_format: { type: "string", description: "e.g. '#,##0.00' or '0.0%'." },
    fill: { type: "string", description: "Hex colour, e.g. '#FFF2CC', or 'none' to clear fill." },
    font_color: { type: "string", description: "Hex colour." },
    wrap_text: { type: "boolean" },
    horizontal_alignment: { type: "string", enum: ["General", "Left", "Center", "Right", "Fill", "Justify", "CenterAcrossSelection", "Distributed"] },
  },
  required: ["address"],
  preview: (a) => {
    const bits = [
      a.bold !== undefined && (isFalse(a.bold) ? "not bold" : "bold"),
      a.italic !== undefined && (isFalse(a.italic) ? "not italic" : "italic"),
      a.font_size && `${a.font_size}pt`,
      a.number_format && `format ${a.number_format}`,
      a.fill && `fill ${a.fill}`,
      a.font_color && `font ${a.font_color}`,
      a.wrap_text !== undefined && (isFalse(a.wrap_text) ? "no wrap" : "wrap"),
      a.horizontal_alignment && String(a.horizontal_alignment).toLowerCase(),
    ].filter(Boolean);
    return `Format ${a.sheet ? `${a.sheet}!` : ""}${a.address}: ${bits.join(", ") || "no change"}`;
  },
});



def("excel", "set_number_format", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Set the number format of a range (e.g. '#,##0.00', '0.0%', 'dd/mm/yyyy').",
  parameters: { sheet: S.sheet, address: { ...S.address, description: "Required." }, format: { type: "string" } },
  required: ["address", "format"],
  preview: (a) => `Format ${a.address} as ${a.format}`,
});

def("excel", "hide_rows", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.2" },
  description: "Hide or show whole rows. Hiding is presentational: the data stays.",
  parameters: { sheet: S.sheet, address: { ...S.address, description: "Rows covered by this range." }, hidden: { type: "boolean", description: "Default true." } },
  required: ["address"],
  preview: (a) => `${isFalse(a.hidden) ? "Show" : "Hide"} rows at ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "hide_columns", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.2" },
  description: "Hide or show whole columns. Hiding is presentational: the data stays.",
  parameters: { sheet: S.sheet, address: { ...S.address, description: "Columns covered by this range." }, hidden: { type: "boolean", description: "Default true." } },
  required: ["address"],
  preview: (a) => `${isFalse(a.hidden) ? "Show" : "Hide"} columns at ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "merge_cells", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.2" },
  description: "Merge a range into one cell. Only the top-left value survives.",
  parameters: { sheet: S.sheet, address: { ...S.address, description: "Required." } },
  required: ["address"],
  preview: (a) => `Merge ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "unmerge_cells", {
  risk: RISK.STRUCTURAL,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.2" },
  description: "Split merged cells apart. Cannot be merged back exactly, so cannot be undone.",
  parameters: { sheet: S.sheet, address: { ...S.address, description: "Required." } },
  required: ["address"],
  preview: (a) => `Unmerge ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});


def("excel", "autofit", {
  risk: RISK.OVERWRITE,
  reversible: false,
  description: "Auto-fit column widths or row heights for a range.",
  parameters: {
    sheet: S.sheet,
    address: S.address,
    dimension: { type: "string", enum: ["columns", "rows", "both"] },
  },
  preview: (a) => `Auto-fit ${a.dimension ?? "columns"} in ${a.address ?? "the used range"}`,
});

def("excel", "resize", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Set column widths or row heights in points.",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Required." },
    column_width: { type: "number", description: "Column width in points (1–1500)." },
    row_height: { type: "number", description: "Row height in points (1–409)." },
  },
  required: ["address"],
  preview: (a) => `Resize ${a.address}${a.column_width ? ` to ${a.column_width} wide` : ""}${a.row_height ? ` ${a.row_height} high` : ""}`,
});

// ─────────────────────────────────────────────────────────── Excel · structure

def("excel", "add_sheet", {
  risk: RISK.ADDITIVE,
  reversible: true,
  description: "Create a new worksheet. Needs approval.",
  parameters: {
    name: { type: "string" },
    activate: { type: "boolean", description: "Make it the active sheet. Default false." },
  },
  required: ["name"],
  preview: (a) => `Add worksheet ${a.name}`,
});

def("excel", "rename_sheet", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  description: "Rename a worksheet.",
  parameters: { sheet: { ...S.sheet, description: "Current name." }, new_name: { type: "string" } },
  required: ["sheet", "new_name"],
  preview: (a) => `Rename ${a.sheet} → ${a.new_name}`,
});

def("excel", "delete_sheet", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  description: "Delete a worksheet and everything on it. Cannot be undone.",
  parameters: { sheet: { ...S.sheet, description: "Required." } },
  required: ["sheet"],
  preview: (a) => `Delete worksheet ${a.sheet}`,
});

def("excel", "duplicate_sheet", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.7" },
  description: "Duplicate a worksheet — the safe way to build a scenario.",
  parameters: { sheet: { ...S.sheet, description: "Source." }, new_name: { type: "string" } },
  required: ["sheet", "new_name"],
  preview: (a) => `Duplicate ${a.sheet} as ${a.new_name}`,
});

def("excel", "insert_rows", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  description: "Insert rows above a cell or range.",
  parameters: { sheet: S.sheet, address: S.address, count: { type: "integer" } },
  required: ["address"],
  preview: (a) => `Insert ${a.count ?? spanCount(a.address, "rows")} row(s) at ${a.address}`,
});

def("excel", "delete_rows", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  description: "Delete rows. Cannot be undone.",
  parameters: { sheet: S.sheet, address: S.address, count: { type: "integer" } },
  required: ["address"],
  preview: (a) => `Delete ${a.count ?? spanCount(a.address, "rows")} row(s) at ${a.address}`,
});

def("excel", "create_table", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.2" },
  description: "Turn a range into a table (adds filter buttons and structured references).",
  parameters: {
    sheet: S.sheet,
    address: S.address,
    name: { type: "string" },
    has_headers: { type: "boolean", description: "Default true." },
  },
  required: ["address"],
  preview: (a) => `Create table${a.name ? ` ${a.name}` : ""} over ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "delete_table", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.2" },
  description: "Remove a table; the cells stay behind. Cannot be undone.",
  parameters: { sheet: S.sheet, table: { type: "string" } },
  required: ["table"],
  preview: (a) => `Remove table ${a.table}`,
});

def("excel", "delete_chart", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  description: "Delete a chart from the sheet. Cannot be undone.",
  parameters: { sheet: S.sheet, chart: { type: "string" } },
  required: ["chart"],
  preview: (a) => `Delete chart ${a.chart}`,
});

def("excel", "delete_pivot", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.8" },
  description: "Delete a pivot table from the sheet. Cannot be undone.",
  parameters: { sheet: S.sheet, pivot: { type: "string" } },
  required: ["pivot"],
  preview: (a) => `Delete pivot ${a.pivot}`,
});

def("excel", "delete_comment", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.10" },
  description: "Delete a comment thread from a cell. Cannot be undone.",
  parameters: { sheet: S.sheet, cell: { type: "string" } },
  required: ["cell"],
  preview: (a) => `Delete comment on ${a.cell}`,
});

def("excel", "delete_named_range", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.4" },
  description: "Remove a workbook defined name. Cannot be undone.",
  parameters: { name: { type: "string" } },
  required: ["name"],
  preview: (a) => `Remove name ${a.name}`,
});

def("excel", "sort_range", {
  risk: RISK.STRUCTURAL,
  reversible: false,
  description: "Sort a range or table by one or more columns.",
  parameters: {
    sheet: S.sheet,
    address: S.address,
    keys: {
      type: "array",
      description: "e.g. [{\"column\":1,\"ascending\":true}] — column is 1-based within the range.",
      items: {
        type: "object",
        properties: { column: { type: "integer" }, ascending: { type: "boolean" } },
        required: ["column"],
      },
    },
    has_header: { type: "boolean", description: "Default true." },
  },
  required: ["address", "keys"],
  preview: (a) => `Sort ${a.sheet ? `${a.sheet}!` : ""}${a.address} by ${Array.isArray(a.keys) ? a.keys.length : 0} column(s)`,
});

def("excel", "freeze_panes", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.7" },
  description: "Freeze rows/columns at a cell, or unfreeze the sheet.",
  parameters: { sheet: S.sheet, address: S.address, freeze: { type: "boolean" } },
  preview: (a) => (isFalse(a.freeze) ? "Unfreeze panes" : `Freeze panes at ${a.address ?? "A2"}`),
});

def("excel", "set_named_range", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.4" },
  description: "Define (or redefine) a workbook-level name pointing at a range.",
  parameters: { name: { type: "string" }, sheet: S.sheet, address: S.address },
  required: ["name", "address"],
  preview: (a) => `Name ${a.address} as ${a.name}`,
});

def("excel", "protect_sheet", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.2" },
  description: "Protect or unprotect a sheet.",
  parameters: { sheet: S.sheet, protect: { type: "boolean" } },
  preview: (a) => (isFalse(a.protect) ? "Unprotect sheet" : "Protect sheet"),
});

// ───────────────────────────────────────────────────────────── Excel · objects

// The chart types the catalogue advertises, in the model's own words. Excel.ChartType wants
// exact PascalCase names (ColumnClustered, XYScatter), which the model does not write and which
// it was being refused for: "column", "pie" and "columnClustered" all failed live (2026-12-01).
// hosts/excel/index.js maps every one of these, in any case, to the name Excel takes.
const CHART_TYPE_NAMES =
  "column (the default), stacked_column, bar, line, line_markers, pie, doughnut (or donut), scatter, area, radar";
const CHART_TYPE_DESCRIPTION = `Any of ${CHART_TYPE_NAMES}; any case, and Excel's own names (ColumnClustered, ColumnStacked, BarClustered, Line, LineMarkers, Pie, Doughnut, XYScatter, Area, Radar) also work.`;

def("excel", "create_chart", {
  risk: RISK.ADDITIVE,
  reversible: true,
  description: "Create a chart from a range and place it on the sheet. Needs approval.",
  parameters: {
    sheet: S.sheet,
    source: { type: "string", description: "Range the chart is built from." },
    chart_type: { type: "string", description: CHART_TYPE_DESCRIPTION },
    title: { type: "string" },
    left: { type: "number", description: "Points from the left edge of the sheet." },
    top: { type: "number", description: "Points from the top edge of the sheet." },
    width: { type: "number", description: "Chart width in points." },
    height: { type: "number", description: "Chart height in points." },
  },
  required: ["source"],
  preview: (a) => `Add a ${a.chart_type ?? "column"} chart of ${a.sheet ? `${a.sheet}!` : ""}${a.source}`,
});

def("excel", "configure_chart", {
  risk: RISK.OVERWRITE,
  reversible: false,
  description: "Change a chart's title, type, legend, axis titles or data labels.",
  parameters: {
    sheet: S.sheet,
    chart: { type: "string", description: "Chart name from list_charts." },
    chart_type: { type: "string", description: CHART_TYPE_DESCRIPTION },
    title: { type: "string" },
    show_legend: { type: "boolean" },
    x_axis_title: { type: "string", description: "Title of the category (horizontal) axis." },
    y_axis_title: { type: "string", description: "Title of the value (vertical) axis." },
    data_labels: { type: "boolean", description: "Show each point's value on the chart." },
  },
  required: ["chart"],
  preview: (a) => `Configure chart ${a.chart}${a.title ? `: title “${clip(a.title, 30)}”` : ""}`,
});

const PIVOT_SUMMARIES = ["sum", "count", "average", "max", "min", "product", "count_numbers"];
const PIVOT_VALUES = {
  type: "array",
  items: {
    type: "object",
    properties: { field: { type: "string" }, summarize_by: { type: "string", enum: PIVOT_SUMMARIES } },
    required: ["field"],
  },
};

def("excel", "read_cell", {
  risk: RISK.READ,
  description: "One cell in full: its value, the text Excel shows, its formula if it has one, and its number format.",
  parameters: { sheet: S.sheet, cell: { type: "string", description: "A1 address, e.g. C7." } },
  required: ["cell"],
  preview: (a) => `Read ${a.sheet ? `${a.sheet}!` : ""}${a.cell}`,
});

def("excel", "snapshot", {
  risk: RISK.READ,
  description: "The workbook at a glance — sheets, used ranges, tables, the selection — as you were given at the start of the conversation. Call it to re-orient after many changes.",
  parameters: { budget: { type: "integer", description: "Rough size in tokens. Default 1200." } },
  preview: () => "Look at the workbook again",
});

def("excel", "add_table_row", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.4" },
  description: "Add one row to a table: at the end, or at a zero-based position among its data rows.",
  parameters: {
    sheet: S.sheet,
    table: { type: "string" },
    values: { type: "array", items: {}, description: "The cells of the row, left to right." },
    index: { type: "integer", description: "Zero-based position among the data rows. Omit to add at the end." },
  },
  required: ["table", "values"],
  preview: (a) => `Add a row to table ${a.table}: ${clip(Array.isArray(a.values) ? a.values.join(" | ") : a.values ?? "", 40)}`,
});

def("excel", "delete_table_row", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.4" },
  description: "Delete one data row of a table (zero-based, not counting the header).",
  parameters: { sheet: S.sheet, table: { type: "string" }, index: { type: "integer" } },
  required: ["table", "index"],
  preview: (a) => `Delete row ${(a.index ?? 0) + 1} of table ${a.table}`,
});

def("excel", "move_sheet", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  description: "Move a sheet to a new place among the tabs (zero-based; 0 is first).",
  parameters: { sheet: { ...S.sheet, description: "Required." }, position: { type: "integer" } },
  required: ["sheet", "position"],
  preview: (a) => `Move ${a.sheet} to position ${(a.position ?? 0) + 1}`,
});

def("excel", "refresh_pivot", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.8" },
  description: "Refresh a pivot table from its source data, or every pivot table when none is named.",
  parameters: { sheet: S.sheet, pivot: { type: "string", description: "Omit to refresh them all." } },
  preview: (a) => (a.pivot ? `Refresh pivot ${a.pivot}` : "Refresh every pivot table"),
});

def("excel", "create_slicer", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.10" },
  description: "Add a slicer — clickable filter buttons — for one field of a table or pivot table.",
  parameters: {
    sheet: { ...S.sheet, description: "Where the slicer goes. Omit for the active sheet." },
    source: { type: "string", description: "The table or pivot table to filter, by name." },
    field: { type: "string", description: "The column or pivot field to slice by." },
    anchor: { type: "string", description: "Cell for its top-left corner, e.g. H2." },
    name: { type: "string" },
  },
  required: ["source", "field"],
  preview: (a) => `Add a slicer for ${a.field} on ${a.source}`,
});

def("excel", "delete_slicer", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.10" },
  description: "Delete a slicer from a sheet. Cannot be undone.",
  parameters: { sheet: S.sheet, slicer: { type: "string" } },
  required: ["slicer"],
  preview: (a) => `Delete slicer ${a.slicer}`,
});

def("excel", "add_image", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.9" },
  description: "Put a picture on a sheet, floating over the cells. Use `attachment` for a picture the user attached to the conversation (1 is the first); otherwise give base64 PNG or JPEG data.",
  parameters: {
    sheet: S.sheet,
    attachment: { type: "integer", description: "Which picture the user attached, counting from 1." },
    base64: { type: "string" },
    anchor: { type: "string", description: "Cell for its top-left corner. Default A1." },
    width: { type: "number", description: "Points. The height follows unless given." },
    height: { type: "number" },
    alt_text: { type: "string", description: "What the picture shows, for people who cannot see it." },
  },
  preview: (a) => `Add ${a.attachment ? `attached picture ${a.attachment}` : "a picture"} at ${a.anchor ?? "A1"}`,
});

def("excel", "delete_shape", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.9" },
  description: "Delete a picture or other shape from a sheet, by name. Cannot be undone.",
  parameters: { sheet: S.sheet, shape: { type: "string" } },
  required: ["shape"],
  preview: (a) => `Delete ${a.shape}`,
});

def("excel", "list_pivots", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.8" },
  description:
    "List the pivot tables in the workbook (or on one sheet): where each one is, the fields it could use, and which are in its rows, columns, filters and values. Read its output with read_range on the address returned.",
  parameters: { sheet: S.sheet },
  preview: (a) => (a.sheet ? `List pivot tables on ${a.sheet}` : "List pivot tables"),
});

def("excel", "update_pivot", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.8" },
  description:
    "Reshape an existing pivot table: set which fields are its rows, columns, filters and values (each list replaces what that area holds; areas you leave out are untouched), and optionally refresh it from its source. Call list_pivots first for the field names.",
  parameters: {
    sheet: S.sheet,
    pivot: { type: "string" },
    rows: { type: "array", items: { type: "string" } },
    columns: { type: "array", items: { type: "string" } },
    filters: { type: "array", items: { type: "string" }, description: "Fields for the report filter area." },
    values: PIVOT_VALUES,
    refresh: { type: "boolean", description: "Re-read the source data." },
  },
  required: ["pivot"],
  preview: (a) => {
    const parts = ["rows", "columns", "filters"].filter((k) => Array.isArray(a[k])).map((k) => `${k}: ${a[k].join(", ") || "none"}`);
    if (Array.isArray(a.values)) parts.push(`values: ${a.values.map((v) => (typeof v === "string" ? `sum of ${v}` : `${v?.summarize_by ?? "sum"} of ${v?.field}`)).join(", ") || "none"}`);
    if (isTrue(a.refresh)) parts.push("refresh");
    return `Reshape pivot ${a.pivot}${parts.length ? ` (${clip(parts.join("; "), 70)})` : ""}`;
  },
});

def("excel", "sort_pivot", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.9" },
  description:
    "Sort a pivot table's row or column field: by its own labels, or by one of the pivot's values (for example regions by Sum of Units, largest first).",
  parameters: {
    sheet: S.sheet,
    pivot: { type: "string" },
    field: { type: "string", description: "A field in the pivot's rows or columns." },
    order: { type: "string", enum: ["asc", "desc"] },
    by: { type: "string", description: "A value to sort by: its name (Sum of Units) or its field (Units). Omit to sort by label." },
  },
  required: ["pivot", "field", "order"],
  preview: (a) => `Sort pivot ${a.pivot} by ${a.by ?? a.field}, ${a.order === "desc" ? "largest first" : "smallest first"}`,
});

def("excel", "filter_pivot", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.12" },
  description: "Show only some items of a pivot field (for example Region: North and South). An empty list clears the filter on that field.",
  parameters: {
    sheet: S.sheet,
    pivot: { type: "string" },
    field: { type: "string" },
    items: { type: "array", items: { type: "string" }, description: "The items to keep. Empty to show everything again." },
  },
  required: ["pivot", "field", "items"],
  preview: (a) => (Array.isArray(a.items) && a.items.length ? `Show only ${clip(a.items.join(", "), 40)} in ${a.field} of pivot ${a.pivot}` : `Show every ${a.field} in pivot ${a.pivot}`),
});

def("excel", "create_pivot", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.8" },
  description:
    "Create a pivot table from a source range into a destination sheet. Summaries such as 'sum', 'count', 'average'.",
  parameters: {
    name: { type: "string" },
    source: { type: "string", description: "Source range (e.g. Data!A1:D100) or Excel table name." },
    dest_sheet: { type: "string" },
    dest: { type: "string", description: "Top-left cell for the pivot, e.g. A3." },
    rows: { type: "array", items: { type: "string" }, description: "Field names for rows." },
    columns: { type: "array", items: { type: "string" } },
    values: PIVOT_VALUES,
  },
  required: ["name", "source", "dest_sheet", "dest", "rows"],
  preview: (a) => `Create pivot ${a.name} at ${a.dest_sheet}!${a.dest} (${Array.isArray(a.rows) ? a.rows.length : 0} row field(s))`,
});

def("excel", "add_comment", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.10" },
  description: "Attach a comment to a cell.",
  parameters: { sheet: S.sheet, cell: { type: "string" }, text: { type: "string" } },
  required: ["cell", "text"],
  preview: (a) => `Comment on ${a.sheet ? `${a.sheet}!` : ""}${a.cell}: “${clip(a.text, 40)}”`,
});

def("excel", "respond_to_comment", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.10" },
  description: "Reply to a comment thread, or resolve it.",
  parameters: {
    sheet: S.sheet,
    cell: { type: "string" },
    text: { type: "string" },
    resolve: { type: "boolean" },
  },
  required: ["cell"],
  preview: (a) => (a.text ? `Reply on ${a.cell}: “${clip(a.text, 40)}”` : `Resolve comment on ${a.cell}`),
});

def("excel", "goal_seek", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description:
    "Find the input value that makes a formula cell reach a target, and put it in the input cell. Needs approval: nothing in the workbook changes until the user applies it, and undo restores the old value.",
  parameters: {
    sheet: S.sheet,
    set_cell: { type: "string", description: "The formula cell to drive, e.g. C10." },
    to_value: { type: "number", description: "Target value for that cell." },
    by_changing: { type: "string", description: "The input cell to vary, e.g. B4." },
    tolerance: { type: "number", description: "Default 1e-6." },
  },
  required: ["set_cell", "to_value", "by_changing"],
  preview: (a) => `Goal seek: set ${a.set_cell} to ${a.to_value} by changing ${a.by_changing}`,
});

// ─────────────────────────────────────────────── Excel · rules, filters, tracing

def("excel", "insert_columns", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  description: "Insert columns to the left of a cell or range.",
  parameters: { sheet: S.sheet, address: S.address, count: { type: "integer", description: "How many columns. Default: as many as the address spans." } },
  required: ["address"],
  preview: (a) => `Insert ${a.count ?? spanCount(a.address, "cols")} column(s) at ${a.address}`,
});

def("excel", "delete_columns", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  description: "Delete columns. Cannot be undone.",
  parameters: { sheet: S.sheet, address: S.address, count: { type: "integer" } },
  required: ["address"],
  preview: (a) => `Delete ${a.count ?? spanCount(a.address, "cols")} column(s) at ${a.address}`,
});

const CF_RULES = ["greater_than", "less_than", "between", "equal_to", "contains_text", "top", "bottom", "duplicates", "above_average", "below_average", "custom_formula", "color_scale", "data_bar"];

def("excel", "conditional_format", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.6" },
  description:
    "Add a conditional formatting rule to a range: highlight cells by value, text, top/bottom N, duplicates, above/below average, a custom formula, or draw a colour scale or data bars. Formatting only: cell values are not changed.",
  parameters: {
    sheet: S.sheet,
    address: S.address,
    rule: { type: "string", enum: CF_RULES },
    value: { type: "string", description: "Threshold number, percentage ('15%'), formula ('=AVERAGE($B$2:$B$10)'), text (for contains_text), or N (for top/bottom)." },
    value2: { type: "string", description: "Upper bound for between (number, percentage, or formula)." },
    formula: { type: "string", description: "Excel formula for custom_formula, e.g. '=C2<AVERAGE($C$2:$C$100)'." },
    fill: { type: "string", description: "Highlight fill as #RRGGBB. Default: a light red." },
    font_color: { type: "string", description: "Text colour as #RRGGBB." },
  },
  required: ["address", "rule"],
  preview: (a) => {
    const where = `${a.sheet ? `${a.sheet}!` : ""}${a.address}`;
    const what = {
      greater_than: `above ${a.value}`,
      less_than: `below ${a.value}`,
      between: `between ${a.value} and ${a.value2}`,
      equal_to: `equal to ${a.value}`,
      contains_text: `containing “${clip(a.value, 20)}”`,
      top: `top ${a.value ?? 10}`,
      bottom: `bottom ${a.value ?? 10}`,
      duplicates: "duplicates",
      above_average: "above average",
      below_average: "below average",
      custom_formula: `matching ${clip(a.formula ?? a.value, 30)}`,
    }[a.rule];
    if (a.rule === "color_scale") return `Colour scale on ${where}`;
    if (a.rule === "data_bar") return `Data bars on ${where}`;
    return `Highlight ${what ?? "cells"} in ${where}`;
  },
});

def("excel", "list_conditional_formats", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.6" },
  description: "List the conditional formatting rules on a range (default: the used range of the sheet).",
  parameters: { sheet: S.sheet, address: S.address },
  preview: (a) => `List conditional formats${a.sheet ? ` on ${a.sheet}` : ""}`,
});

def("excel", "clear_conditional_formats", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.6" },
  description: "Remove every conditional formatting rule from a range. Cannot be undone.",
  parameters: { sheet: S.sheet, address: S.address },
  required: ["address"],
  preview: (a) => `Remove conditional formats from ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "data_validation", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.8" },
  description:
    "Restrict what can be typed into a range: a drop-down list of choices, a whole number or decimal within bounds, or a maximum text length. Use type \"clear\" to remove the restriction.",
  parameters: {
    sheet: S.sheet,
    address: S.address,
    type: { type: "string", enum: ["list", "whole_number", "decimal", "text_length", "clear"] },
    values: { type: "array", description: "The choices, for a list.", items: { type: "string" } },
    source: { type: "string", description: "Optional range reference for a drop-down list, e.g. 'Lists!A1:A20'." },
    min: { type: "number" },
    max: { type: "number" },
    error_message: { type: "string", description: "Shown when someone types something that is not allowed." },
  },
  required: ["address", "type"],
  preview: (a) => {
    const where = `${a.sheet ? `${a.sheet}!` : ""}${a.address}`;
    if (a.type === "clear") return `Remove data validation from ${where}`;
    if (a.type === "list") return `Drop-down list on ${where}: ${clip(Array.isArray(a.values) ? a.values.join(", ") : a.source ?? a.values ?? "", 40)}`;
    const bounds = a.min !== undefined && a.max !== undefined ? `${a.min}–${a.max}` : a.max !== undefined ? `at most ${a.max}` : `at least ${a.min ?? 0}`;
    return `Only allow ${String(a.type).replace("_", " ")} ${bounds} in ${where}`;
  },
});

def("excel", "filter", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.9" },
  description:
    "Filter a range with a header row so only matching rows show: by a list of values, or by a condition such as \">100\" or \"<>Closed\". Rows are hidden, not deleted. Use clear:true to show everything again.",
  parameters: {
    sheet: S.sheet,
    address: { type: "string", description: "The range including its header row, e.g. A1:E200." },
    column: { type: "integer", description: "Which column of the range to filter on, counting from 1." },
    values: { type: "array", description: "Show rows whose cell is one of these.", items: { type: "string" } },
    criterion: { type: "string", description: "A condition, e.g. \">100\", \"<=0\", \"<>Closed\"." },
    clear: { type: "boolean", description: "Remove the filter from the sheet." },
  },
  preview: (a) => {
    if (isTrue(a.clear)) return `Clear the filter${a.sheet ? ` on ${a.sheet}` : ""}`;
    const what = Array.isArray(a.values) && a.values.length ? clip(a.values.join(", "), 30) : a.criterion ?? "…";
    return `Filter ${a.sheet ? `${a.sheet}!` : ""}${a.address ?? "the range"} where column ${a.column ?? 1} is ${what}`;
  },
});

def("excel", "find_errors", {
  risk: RISK.READ,
  description:
    "Find cells showing an error (#DIV/0!, #REF!, #N/A, #NAME?, #VALUE!, #NUM!, #NULL!, #SPILL!, #CALC!) with the formula in each. Searches one sheet, or every sheet when none is named. Start here when asked why something is broken.",
  parameters: { sheet: { type: "string", description: "Worksheet name. Omit to search the whole workbook." }, max: { type: "integer", description: "Default 50." } },
  preview: (a) => `Find errors${a.sheet ? ` on ${a.sheet}` : " in the workbook"}`,
});

def("excel", "trace", {
  risk: RISK.READ,
  description:
    "Follow a formula one step: the cells it reads (precedents) or the cells that read it (dependents), each with its current value and formula. Use it to walk from an error back to its cause, or to see what a change would affect.",
  parameters: {
    sheet: S.sheet,
    cell: { type: "string", description: "One cell, e.g. D14." },
    direction: { type: "string", enum: ["precedents", "dependents"], description: "Default precedents." },
  },
  required: ["cell"],
  preview: (a) => `Trace ${a.direction ?? "precedents"} of ${a.sheet ? `${a.sheet}!` : ""}${a.cell}`,
});

def("excel", "calculate", {
  risk: RISK.READ,
  description: "Force a recalculation, then return the values of a range (read-after-write).",
  parameters: { sheet: S.sheet, address: S.address },
  preview: (a) => (a.address ? `Recalculate and read ${a.sheet ? `${a.sheet}!` : ""}${a.address}` : `Recalculate ${a.sheet ? `sheet ${a.sheet}` : "the workbook"}`),
});

// ───────────────────────────────────────────── Excel · power-user & audit verbs

def("excel", "set_borders", {
  risk: RISK.OVERWRITE,
  reversible: false,
  description:
    "Apply borders to a range: 'grid' (all edges thin), 'box' (outer edges only), 'total' (top thin + bottom double accounting underline), 'underline' (bottom thin), or 'none' (clear borders).",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Required." },
    preset: { type: "string", enum: ["grid", "box", "total", "underline", "none"] },
    color: { type: "string", description: "Hex border colour, e.g. '#D1D5DB' or '#111827'." },
    weight: { type: "string", enum: ["Hairline", "Thin", "Medium", "Thick"], description: "Default Thin." },
  },
  required: ["address", "preset"],
  preview: (a) => `Set ${a.preset} borders on ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "set_page_setup", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.9" },
  description: "Configure print & PDF export layout for a worksheet: orientation, fit-to-pages wide/tall, repeat header rows, gridlines, and paper size.",
  parameters: {
    sheet: S.sheet,
    orientation: { type: "string", enum: ["portrait", "landscape"] },
    fit_to_pages_wide: { type: "integer", description: "e.g. 1 to fit all columns onto one page wide." },
    fit_to_pages_tall: { type: "integer", description: "0 for automatic vertical paging, or a positive integer." },
    print_title_rows: { type: "string", description: "Header rows repeated on every printed page, e.g. '1:2'." },
    print_gridlines: { type: "boolean" },
    paper_size: { type: "string", enum: ["A4", "Letter", "Legal", "A3"] },
  },
  preview: (a) => `Configure print layout for ${a.sheet ?? "active sheet"}`,
});

def("excel", "find_and_replace", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.9" },
  description: "Find and replace text across a range or an entire sheet in one operation.",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Range to search; omit for the sheet's used range." },
    query: { type: "string", description: "Text to find." },
    replace: { type: "string", description: "Replacement text." },
    match_case: { type: "boolean", description: "Default false." },
    complete_match: { type: "boolean", description: "Match whole cell only. Default false." },
  },
  required: ["query", "replace"],
  preview: (a) => `Replace “${clip(a.query, 24)}” → “${clip(a.replace, 24)}” on ${a.sheet ?? "active sheet"}`,
});

def("excel", "remove_duplicates", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.9" },
  description: "Remove duplicate rows from a range based on one or more 1-based column indices within the range. Cannot be undone.",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Required." },
    columns: { type: "array", items: { type: "integer" }, description: "1-based column indices to compare (e.g. [1, 2]). Omit to compare all columns." },
    has_header: { type: "boolean", description: "Default true." },
  },
  required: ["address"],
  preview: (a) => `Remove duplicate rows in ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "set_tab_color", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.7" },
  description: "Set a worksheet tab colour (e.g. '#2563EB' for inputs, '#10B981' for outputs), or empty string to clear.",
  parameters: {
    sheet: S.sheet,
    color: { type: "string", description: "Hex colour like '#2563EB', or '' to reset." },
  },
  required: ["color"],
  preview: (a) => (a.color ? `Colour tab ${a.sheet ?? "active sheet"} ${a.color}` : `Reset tab colour on ${a.sheet ?? "active sheet"}`),
});

def("excel", "set_internal_link", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.7" },
  description: "Add an internal workbook navigation hyperlink on a cell pointing to another sheet/cell (e.g. target_sheet='Summary', target_cell='A1'). Never links outside the workbook.",
  parameters: {
    sheet: S.sheet,
    cell: { type: "string", description: "Cell to hold the link, e.g. A2." },
    target_sheet: { type: "string", description: "Destination worksheet name." },
    target_cell: { type: "string", description: "Destination cell address, default 'A1'." },
    label: { type: "string", description: "Text displayed in the cell." },
  },
  required: ["cell", "target_sheet"],
  preview: (a) => `Link ${a.cell} → ${a.target_sheet}!${a.target_cell ?? "A1"}`,
});

def("excel", "group_rows", {
  risk: RISK.STRUCTURAL,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.10" },
  description: "Group or ungroup rows into a collapsible outline section.",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Rows to group, e.g. '4:12' or 'A4:A12'." },
    ungroup: { type: "boolean", description: "True to ungroup instead of grouping." },
  },
  required: ["address"],
  preview: (a) => `${isTrue(a.ungroup) ? "Ungroup" : "Group"} rows ${a.address}`,
});

def("excel", "group_columns", {
  risk: RISK.STRUCTURAL,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.10" },
  description: "Group or ungroup columns into a collapsible outline section.",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Columns to group, e.g. 'C:F' or 'C1:F1'." },
    ungroup: { type: "boolean", description: "True to ungroup instead of grouping." },
  },
  required: ["address"],
  preview: (a) => `${isTrue(a.ungroup) ? "Ungroup" : "Group"} columns ${a.address}`,
});

def("excel", "inspect_formulas", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.4" },
  description:
    "One-shot formula audit of a sheet or range: reports formula errors (#REF!, #DIV/0!, etc.), hardcoded numeric constants embedded inside formula columns, volatile functions (INDIRECT, OFFSET, NOW, TODAY, RAND), and external workbook references in one call.",
  parameters: {
    sheet: S.sheet,
    address: S.address,
  },
  preview: (a) => `Audit formulas on ${a.sheet ?? "active sheet"}${a.address ? `!${a.address}` : ""}`,
});

def("excel", "summarize_column", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.4" },
  description:
    "One-shot statistical profile of one or more columns in a range: count, non-empty, missing, unique count, plus numeric min/max/mean/median/stdev/p25/p75 and top categorical frequencies — computed locally without dumping hundreds of raw rows into chat.",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Range including header row, e.g. 'A1:E500'. Omit for used range." },
    has_header: { type: "boolean", description: "Default true." },
  },
  preview: (a) => `Profile columns in ${a.sheet ? `${a.sheet}!` : ""}${a.address ?? "used range"}`,
});

def("excel", "insert_table_column", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.4" },
  description: "Add a new column (with optional formula or values) to an existing Excel Table.",
  parameters: {
    sheet: S.sheet,
    table: { type: "string", description: "Table name." },
    name: { type: "string", description: "Header name for the new column." },
    formula: { type: "string", description: "Optional formula applied to every data row, e.g. '=[@Price]*[@Qty]'." },
    values: { type: "array", items: {}, description: "Optional per-row values if not using a formula." },
    index: { type: "integer", description: "Optional zero-based column index; omit to append at the right." },
  },
  required: ["table", "name"],
  preview: (a) => `Add column “${a.name}” to table ${a.table}`,
});

def("excel", "toggle_table_totals", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.4" },
  description: "Show or hide an Excel Table's structured Total Row, optionally setting column totals (e.g. { Score: 'average', Revenue: 'sum' }).",
  parameters: {
    sheet: S.sheet,
    table: { type: "string", description: "Table name." },
    show: { type: "boolean", description: "Default true." },
    totals: { type: "object", description: "Map of column header name → 'sum'|'average'|'count'|'min'|'max' or label string." },
  },
  required: ["table"],
  preview: (a) => `${isFalse(a.show) ? "Hide" : "Show"} totals row on table ${a.table}`,
});

def("excel", "set_table_style", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.3" },
  description: "Style an existing Excel Table: built-in style name (e.g. 'TableStyleMedium2', 'TableStyleLight9'), banded rows/columns, and filter dropdown visibility.",
  parameters: {
    sheet: S.sheet,
    table: { type: "string", description: "Table name." },
    style: { type: "string", description: "Excel table style name, e.g. 'TableStyleMedium2'." },
    banded_rows: { type: "boolean" },
    banded_columns: { type: "boolean" },
    filter_button: { type: "boolean" },
  },
  required: ["table"],
  preview: (a) => `Style table ${a.table}${a.style ? ` (${a.style})` : ""}`,
});

def("excel", "dependency_map", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.4" },
  description:
    "Map cross-sheet formula dependencies across the workbook: returns directed edges (fromSheet → toSheet with reference counts), orphan sheets, mutual cross-sheet cycles, and per-sheet formula totals.",
  parameters: {},
  preview: () => "Map workbook cross-sheet formula dependencies",
});

def("excel", "compare_ranges", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.4" },
  description:
    "Compare two ranges cell-by-cell (e.g. Budget vs Actuals or v1 vs v2): returns changed cell count, value/formula diffs, numeric deltas & percent changes, and total numeric variance.",
  parameters: {
    sheet_a: { type: "string", description: "First worksheet name (baseline). Omit for active sheet." },
    address_a: { type: "string", description: "First range, e.g. 'A1:F20'." },
    sheet_b: { type: "string", description: "Second worksheet name (comparison). Defaults to sheet_a (or active sheet)." },
    address_b: { type: "string", description: "Second range. Defaults to address_a." },
    tolerance: { type: "number", description: "Ignore numeric differences smaller than this threshold. Default 1e-9." },
  },
  required: ["address_a"],
  preview: (a) => `Compare ${a.sheet_a ? `${a.sheet_a}!` : ""}${a.address_a} vs ${a.sheet_b ? `${a.sheet_b}!` : ""}${a.address_b ?? a.address_a}`,
});

def("excel", "clean_range", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.4" },
  description:
    "Clean messy imported data in one pass while preserving all formula cells: trims extra whitespace, optionally coerces text-stored numbers/currency/percentages into true numbers, and normalises text casing.",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Range to clean, e.g. 'A2:F200'." },
    trim: { type: "boolean", description: "Trim leading/trailing and collapsed internal whitespace. Default true." },
    coerce_numbers: { type: "boolean", description: "Convert text-stored numbers ('$1,234.50', '42%', ' 120 ') to numeric values. Default true." },
    text_case: { type: "string", enum: ["none", "title", "upper", "lower"], description: "Optional casing transform on text cells. Default 'none'." },
  },
  required: ["address"],
  preview: (a) => `Clean data in ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "list_filters", {
  risk: RISK.READ,
  requires: { set: "ExcelApi", version: "1.9" },
  description: "Inspect active AutoFilter criteria on a worksheet and its Excel Tables so you know which rows are currently hidden.",
  parameters: { sheet: S.sheet },
  preview: (a) => `Inspect active filters${a.sheet ? ` on ${a.sheet}` : ""}`,
});

def("excel", "convert_to_values", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.4" },
  description: "Freeze formulas in a range to their current calculated values (Undo restores the original formulas).",
  parameters: {
    sheet: S.sheet,
    address: { ...S.address, description: "Range whose formulas should be frozen to values." },
  },
  required: ["address"],
  preview: (a) => `Convert formulas to values in ${a.sheet ? `${a.sheet}!` : ""}${a.address}`,
});

def("excel", "set_sheet_visibility", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "ExcelApi", version: "1.4" },
  description: "Show, hide, or very-hide a worksheet (`Visible`, `Hidden`, or `VeryHidden`).",
  parameters: {
    sheet: { type: "string", description: "Worksheet name." },
    visibility: { type: "string", enum: ["Visible", "Hidden", "VeryHidden"] },
  },
  required: ["sheet", "visibility"],
  preview: (a) => `Set sheet “${a.sheet}” visibility to ${a.visibility}`,
});

def("excel", "configure_chart_series", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "ExcelApi", version: "1.8" },
  description:
    "Fine-tune a single series on an existing Excel chart: fill/line colour, data labels (value/percentage/category/number format), trendline (Linear, Exponential, Polynomial, MovingAverage, or 'none'), and primary/secondary axis.",
  parameters: {
    sheet: S.sheet,
    chart: { type: "string", description: "Chart name or zero-based index." },
    series_index: { type: "integer", description: "Zero-based series index. Default 0." },
    color: { type: "string", description: "Series fill/line colour as #RRGGBB." },
    show_data_labels: { type: "boolean" },
    show_percentage: { type: "boolean" },
    show_category: { type: "boolean" },
    number_format: { type: "string", description: "Data label number format, e.g. '#,##0' or '0.0%'." },
    trendline: { type: "string", enum: ["Linear", "Exponential", "Polynomial", "MovingAverage", "none"] },
    axis_group: { type: "string", enum: ["Primary", "Secondary"] },
  },
  required: ["chart"],
  preview: (a) => `Configure series ${(a.series_index ?? 0) + 1} on chart “${a.chart}”`,
});
