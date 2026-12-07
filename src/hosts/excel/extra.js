// The Excel verbs used less often: pivots, slicers, pictures, conditional formats,
// validation, filters, tracing, goal seek and a few structural ones.
//
// They are part of the same adapter (index.js) and use its helpers, handed over in `h`;
// they live here so that they are downloaded the first time one is called rather than
// every time the pane opens.

import { HostError, CODES, asHostError } from "../../core/errors.js";
import { normaliseColour } from "../../core/colour.js";
import { asBoolean } from "../../core/verbs.js";
import { parseRange, formatRange, formatCell, columnToNumber, numberToColumn, qualifyFormula, quoteSheet, formulaReferences } from "../../core/a1.js";
import { excelAnchor, parseAnchor } from "../../core/citations.js";

const NO_AXES_CHARTS = new Set(["Pie", "Doughnut", "PieExploded", "PieOfPie", "BarOfPie", "DoughnutExploded"]);

/** Convert a local A1 address ("B2:B9", "A1", "B:B", "1:2") to absolute "$B$2:$B$9" notation for defined names. */
function toAbsoluteAddress(address) {
  const p = parseRange(address);
  if (p.entireColumn) return `$${numberToColumn(p.start.col)}:$${numberToColumn(p.end.col)}`;
  if (p.entireRow) return `$${p.start.row}:$${p.end.row}`;
  const a = `$${numberToColumn(p.start.col)}$${p.start.row}`;
  const b = `$${numberToColumn(p.end.col)}$${p.end.row}`;
  return a === b ? a : `${a}:${b}`;
}

export function extraVerbs(h) {
  const { Excel, run, sheetOf, tableOf, pivotOf, describePivot, fieldNamer, bareAddress, usedRangeOf, describeTarget, wholeColumns, splitAddress, resolveRef, parseAreaAddresses, commentOn, wholeRows, guardAddress, guardSheetName, guardDefinedName, impl, aggregation, summaryName, ERROR_VALUE, chartType, LIMITS, toMatrix, widthOf, asLiteral, setFormulas } = h;

  /** Find the first Excel Table on `ws` whose range overlaps `address`, or null. */
  async function tableOverlapping(ctx, ws, address) {
    ws.load("name");
    ws.tables.load("items/name");
    await ctx.sync();
    if (!ws.tables.items.length) return null;
    const target = parseRange(bareAddress(address));
    const entries = ws.tables.items.map((table) => {
      const range = table.getRange();
      range.load("address");
      return { table, range };
    });
    await ctx.sync();
    for (const entry of entries) {
      const bounds = parseRange(bareAddress(entry.range.address));
      const overlaps =
        target.start.row <= bounds.end.row && bounds.start.row <= target.end.row &&
        target.start.col <= bounds.end.col && bounds.start.col <= target.end.col;
      if (overlaps) return { table: entry.table, address: bareAddress(entry.range.address), bounds };
    }
    return null;
  }

  return {
    /** Render a range as an image, so a model that can see is shown the formatting. */
    async "excel.capture_range"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = args.address ? ws.getRange(args.address) : ws.getUsedRangeOrNullObject();
        range.load(["address", "isNullObject"]);
        await ctx.sync();
        if (range.isNullObject) throw new HostError(CODES.INVALID, `${ws.name} is empty, so there is nothing to render`);
        if (typeof range.getImage !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this version of Excel cannot render a range as an image (it needs ExcelApi 1.7); read the formats instead");
        }
        const image = range.getImage(); // base64 PNG, at the range's own size
        await ctx.sync();
        return { label: `${ws.name}!${bareAddress(range.address)}`, base64: image.value, mime: "image/png" };
      });
    },

    async "excel.evaluate"(args = {}) {
      // Computed on a scratch sheet, then removed: the user's cells are never
      // written to just to answer a question.
      const scratch = "_llm_office_scratch";
      return run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        const had = sheets.items.some((s) => s.name === scratch);
        // The formula runs on the scratch sheet, where "B2:B33" would mean the scratch
        // sheet's own empty cells and every total would come back as 0. Point sheet-less
        // references at the sheet the user means before moving the formula.
        let home = args.sheet ?? null;
        if (!home) {
          const active = sheets.getActiveWorksheet();
          active.load("name");
          await ctx.sync();
          home = active.name;
        }
        const formula = qualifyFormula(args.formula, home);
        const ws = had ? sheets.getItem(scratch) : sheets.add(scratch);
        // Hidden from the start: the user should never see a tab appear and vanish.
        if (!had) ws.visibility = "Hidden";
        const cell = ws.getRange("A1");
        try {
          setFormulas(cell, [[formula]]);
          ctx.workbook.application?.calculate?.("Full");
          await ctx.sync();
          cell.load("values");
          await ctx.sync();
          return { formula: args.formula, evaluated: formula, sheet: home, value: cell.values?.[0]?.[0] };
        } finally {
          // Whatever happened — a formula Excel rejects, a sync that failed — the scratch
          // sheet does not stay in the user's workbook.
          try {
            if (!had) ws.delete();
            else cell.clear("Contents");
            await ctx.sync();
          } catch { /* the workbook is unreachable; there is nothing more to tidy */ }
        }
      });
    },

    async "excel.fill_down"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "fill_down needs an address covering at least two rows, e.g. B2:B20");
      const ref = resolveRef(args.sheet, args.address);
      const parsed = parseRange(ref.address);
      if (parsed.end.row <= parsed.start.row) {
        throw new HostError(CODES.INVALID, `${args.address} is one row; fill_down needs at least two`);
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        // What a person means by "copy this formula down": the first row of the range is
        // the pattern, the rest receives it, references shifting row by row — the fill
        // handle with "Copy Cells".
        const cols = parsed.end.col - parsed.start.col + 1;
        const first = ws.getRangeByIndexes(parsed.start.row - 1, parsed.start.col - 1, 1, cols);
        first.autoFill(ws.getRange(ref.address), "FillCopy");
        await ctx.sync();
        return { sheet: ws.name, address: ref.address, filled_rows: parsed.end.row - parsed.start.row };
      });
    },

    async "excel.hide_rows"(args = {}) {
      const hidden = asBoolean(args.hidden, "hidden") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address);
        range.rowHidden = hidden;
        await ctx.sync();
        return { sheet: ws.name, address: args.address, hidden, dimension: "rows" };
      });
    },

    async "excel.hide_columns"(args = {}) {
      const hidden = asBoolean(args.hidden, "hidden") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address);
        range.columnHidden = hidden;
        await ctx.sync();
        return { sheet: ws.name, address: args.address, hidden, dimension: "columns" };
      });
    },

    async "excel.merge_cells"(args = {}) {
      const ref = resolveRef(args.sheet, args.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        try {
          range.merge();
          await ctx.sync();
        } catch (err) {
          const hit = await tableOverlapping(ctx, ws, ref.address);
          if (hit) {
            throw new HostError(
              CODES.INVALID,
              `cannot merge ${ref.address} because it overlaps Excel Table “${hit.table.name}” (${hit.address}); move the merged cells outside the table (writing adjacent to a table can auto-expand it) or delete the table first`,
            );
          }
          throw err;
        }
        return { sheet: ws.name, address: ref.address, merged: true };
      });
    },

    async "excel.unmerge_cells"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address);
        range.unmerge();
        await ctx.sync();
        return { sheet: ws.name, address: args.address, merged: false };
      });
    },

    async "excel.duplicate_sheet"(args = {}) {
      guardSheetName(args.new_name, { required: false });
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        // copy() takes where to put the copy, not what to call it: the name is set after.
        const copy = ws.copy("End");
        if (args.new_name) copy.name = args.new_name;
        copy.load("name");
        await ctx.sync();
        return { from: ws.name, to: copy.name };
      });
    },

    async "excel.protect_sheet"(args = {}) {
      const protect = asBoolean(args.protect, "protect") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        if (!protect) ws.protection.unprotect();
        else ws.protection.protect();
        await ctx.sync();
        return { sheet: ws.name, protected: protect };
      });
    },

    async "excel.configure_chart"(args = {}) {
      // The type takes the same names as create_chart, since a model changing a chart's type
      // writes the same thing it wrote when making one.
      const type = args.chart_type === undefined ? null : chartType(args.chart_type);
      const showLegend = asBoolean(args.show_legend, "show_legend");
      const dataLabels = asBoolean(args.data_labels, "data_labels");
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const chart = ws.charts.getItem(args.chart);
        if (args.x_axis_title !== undefined || args.y_axis_title !== undefined) {
          chart.load("chartType");
          await ctx.sync();
          const effectiveType = type ?? chart.chartType;
          if (NO_AXES_CHARTS.has(effectiveType)) {
            throw new HostError(CODES.INVALID, `${effectiveType} charts do not have category or value axes, so axis titles cannot be set`);
          }
        }
        if (type) chart.chartType = type;
        if (args.title !== undefined) {
          chart.title.visible = Boolean(args.title);
          if (args.title) chart.title.text = args.title;
        }
        if (showLegend !== undefined) chart.legend.visible = showLegend;
        const axisTitle = (axis, text) => {
          axis.title.visible = Boolean(text);
          if (text) axis.title.text = text;
        };
        if (args.x_axis_title !== undefined) axisTitle(chart.axes.categoryAxis, args.x_axis_title);
        if (args.y_axis_title !== undefined) axisTitle(chart.axes.valueAxis, args.y_axis_title);
        if (dataLabels !== undefined) chart.dataLabels.showValue = dataLabels;
        await ctx.sync();
        return { chart: args.chart, title: args.title || null, ...(type ? { chart_type: type } : {}) };
      });
    },

    async "excel.create_pivot"(args = {}) {
      return run(async (ctx) => {
        let sourceRange = null;
        if (!args.source.includes("!") && !args.source.includes(":") && typeof ctx.workbook.tables?.getItemOrNullObject === "function") {
          const tbl = ctx.workbook.tables.getItemOrNullObject(args.source);
          tbl.load("isNullObject");
          await ctx.sync();
          if (!tbl.isNullObject) sourceRange = tbl.getRange();
        }
        if (!sourceRange) {
          const src = args.source.includes("!") ? args.source : `${args.dest_sheet}!${args.source}`;
          const { sheet: srcSheet, address: srcAddr } = splitAddress(src);
          sourceRange = ctx.workbook.worksheets.getItem(srcSheet || args.dest_sheet).getRange(srcAddr);
        }
        const dest = ctx.workbook.worksheets.getItem(args.dest_sheet).getRange(args.dest);
        const pivot = ctx.workbook.worksheets.getItem(args.dest_sheet).pivotTables.add(args.name, sourceRange, dest);
        for (const field of args.rows ?? []) pivot.rowHierarchies.add(pivot.hierarchies.getItem(field));
        for (const field of args.columns ?? []) pivot.columnHierarchies.add(pivot.hierarchies.getItem(field));
        for (const v of args.values ?? []) {
          const data = pivot.dataHierarchies.add(pivot.hierarchies.getItem(typeof v === "string" ? v : v.field));
          // "summarize_by" was accepted and ignored: every value came out as Excel's default.
          if (v?.summarize_by) data.summarizeBy = aggregation(v.summarize_by);
        }
        pivot.load("name");
        await ctx.sync();
        return { pivot: pivot.name, sheet: args.dest_sheet, at: args.dest };
      });
    },

    async "excel.delete_pivot"(args = {}) {
      return run(async (ctx) => {
        const pivot = await pivotOf(ctx, args);
        pivot.delete();
        await ctx.sync();
        return { deleted: args.pivot };
      });
    },

    async "excel.add_table_row"(args = {}) {
      return run(async (ctx) => {
        const { table, rows } = await tableOf(ctx, args);
        const at = Number.isInteger(args.index) && args.index >= 0 && args.index < rows ? args.index : null;
        table.rows.add(at, [Array.isArray(args.values) ? args.values : [args.values]]);
        await ctx.sync();
        return { table: args.table, index: at ?? rows, rows: rows + 1 };
      });
    },

    async "excel.delete_table_row"(args = {}) {
      return run(async (ctx) => {
        const { table, rows } = await tableOf(ctx, args);
        if (!(args.index >= 0 && args.index < rows)) throw new HostError(CODES.BOUNDS, `table ${args.table} has ${rows} data rows; there is no row ${Number(args.index) + 1}`);
        const row = table.rows.getItemAt(args.index);
        row.load("values");
        await ctx.sync();
        const values = row.values?.[0] ?? [];
        row.delete();
        await ctx.sync();
        return { table: args.table, index: args.index, rows: rows - 1, deleted: values };
      });
    },

    async "excel.move_sheet"(args = {}) {
      return run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        const ws = sheets.getItem(args.sheet);
        ws.load("name,position");
        await ctx.sync();
        const last = sheets.items.length - 1;
        if (!(args.position >= 0 && args.position <= last)) throw new HostError(CODES.BOUNDS, `position ${args.position} is out of range: the workbook has ${last + 1} sheets, so 0 to ${last}`);
        const before = ws.position;
        ws.position = args.position;
        await ctx.sync();
        return { sheet: ws.name, position: args.position, before };
      });
    },

    async "excel.refresh_pivot"(args = {}) {
      return run(async (ctx) => {
        if (args.pivot) (await pivotOf(ctx, args)).refresh();
        else ctx.workbook.pivotTables.refreshAll();
        await ctx.sync();
        return { refreshed: args.pivot ?? "all" };
      });
    },

    async "excel.create_slicer"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        // Checked here, by name, so that a wrong one is refused with the names there
        // are rather than as Excel's "ItemNotFound" after the fact.
        const tables = ctx.workbook.tables;
        const pivots = ctx.workbook.pivotTables;
        tables.load("items/name");
        pivots.load("items/name");
        await ctx.sync();
        const sources = [...tables.items, ...pivots.items].map((s) => s.name);
        const source = sources.find((n) => n.toLowerCase() === String(args.source ?? "").toLowerCase());
        if (!source) throw new HostError(CODES.INVALID, `there is no table or pivot table “${args.source}” to slice; ${sources.length ? `the workbook has ${sources.join(", ")}` : "the workbook has none"}`);
        const slicer = ws.slicers.add(source, args.field);
        if (args.name) slicer.name = args.name;
        if (args.anchor) {
          const at = ws.getRange(args.anchor);
          at.load("left,top");
          await ctx.sync();
          slicer.left = at.left;
          slicer.top = at.top;
        }
        slicer.load("name");
        await ctx.sync();
        return { sheet: ws.name, slicer: slicer.name, source, field: args.field };
      });
    },

    async "excel.delete_slicer"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const slicer = ws.slicers.getItemOrNullObject(args.slicer);
        slicer.load("isNullObject");
        await ctx.sync();
        if (slicer.isNullObject) throw new HostError(CODES.INVALID, `there is no slicer “${args.slicer}” on ${ws.name}`);
        slicer.delete();
        await ctx.sync();
        return { deleted: args.slicer };
      });
    },

    async "excel.add_image"(args = {}) {
      const base64 = String(args.base64 ?? "").replace(/^data:[^;]+;base64,/, "");
      if (!base64) throw new HostError(CODES.INVALID, "add_image needs a picture: `attachment` (one the user attached) or `base64`");
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const at = ws.getRange(args.anchor ?? "A1");
        at.load("left,top");
        await ctx.sync();
        const shape = ws.shapes.addImage(base64);
        shape.left = at.left;
        shape.top = at.top;
        // The proportions are locked, so one of the two is enough; both is the caller's choice.
        if (args.width) shape.width = Number(args.width);
        if (args.height) shape.height = Number(args.height);
        if (args.alt_text) shape.altTextDescription = String(args.alt_text);
        shape.load("name");
        await ctx.sync();
        return { sheet: ws.name, shape: shape.name, anchor: args.anchor ?? "A1" };
      });
    },

    async "excel.delete_shape"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const shape = ws.shapes.getItemOrNullObject(args.shape);
        shape.load("isNullObject");
        await ctx.sync();
        if (shape.isNullObject) throw new HostError(CODES.INVALID, `there is no shape “${args.shape}” on ${ws.name}`);
        shape.delete();
        await ctx.sync();
        return { deleted: args.shape };
      });
    },

    async "excel.list_pivots"(args = {}) {
      return run(async (ctx) => {
        const tables = args.sheet ? sheetOf(ctx, args.sheet).pivotTables : ctx.workbook.pivotTables;
        tables.load("items/name");
        await ctx.sync();
        const pivots = [];
        for (const pivot of tables.items) pivots.push(await describePivot(ctx, pivot));
        return { pivots };
      });
    },

    async "excel.update_pivot"(args = {}) {
      return run(async (ctx) => {
        const pivot = await pivotOf(ctx, args);
        const before = await describePivot(ctx, pivot);
        const field = fieldNamer(before);
        const AXES = { rows: pivot.rowHierarchies, columns: pivot.columnHierarchies, filters: pivot.filterHierarchies };
        const wanted = {};
        for (const axis of Object.keys(AXES)) if (Array.isArray(args[axis])) wanted[axis] = args[axis].map(field);
        const values = Array.isArray(args.values) ? args.values.map((v) => ({ field: field(typeof v === "string" ? v : v?.field), by: typeof v === "string" ? null : v?.summarize_by ?? null })) : null;
        if (values) for (const v of values) if (v.by) aggregation(v.by); // refuse a bad summary before touching anything
        const placed = Object.entries(wanted).flatMap(([axis, names]) => names.map((name) => [name, axis]));
        for (const [name, axis] of placed) {
          const other = placed.find(([n, a]) => n === name && a !== axis);
          if (other) throw new HostError(CODES.INVALID, `${name} cannot be in both ${axis} and ${other[1]}: a field sits on one axis of a pivot table`);
        }
        if (!placed.length && !Object.keys(wanted).length && !values && !args.refresh) {
          throw new HostError(CODES.INVALID, "update_pivot needs something to change: rows, columns, filters, values or refresh");
        }

        // Empty each area being set, then fill it in the order asked for: adding to a
        // collection appends, so this is the only way to get the order right.
        // …except Excel's own Values hierarchy, which sits among the columns and cannot be removed.
        for (const axis of Object.keys(wanted)) for (const item of AXES[axis].items) if (before.fields.includes(item.name)) AXES[axis].remove(item);
        if (values) for (const item of pivot.dataHierarchies.items) pivot.dataHierarchies.remove(item);
        await ctx.sync();
        for (const [axis, names] of Object.entries(wanted)) for (const name of names) AXES[axis].add(pivot.hierarchies.getItem(name));
        for (const v of values ?? []) {
          const data = pivot.dataHierarchies.add(pivot.hierarchies.getItem(v.field));
          if (v.by) data.summarizeBy = aggregation(v.by);
        }
        const refresh = asBoolean(args.refresh, "refresh") ?? false;
        if (refresh) pivot.refresh();
        await ctx.sync();
        const after = await describePivot(ctx, pivot);
        return { ...after, refreshed: refresh };
      });
    },

    async "excel.sort_pivot"(args = {}) {
      return run(async (ctx) => {
        const pivot = await pivotOf(ctx, args);
        const shape = await describePivot(ctx, pivot);
        const name = fieldNamer(shape)(args.field);
        if (![...shape.rows, ...shape.columns].includes(name)) {
          throw new HostError(CODES.INVALID, `${name} is not in the rows or columns of ${shape.name}, so there is nothing to sort; rows: ${shape.rows.join(", ") || "none"}; columns: ${shape.columns.join(", ") || "none"}`);
        }
        const order = args.order === "desc" ? "Descending" : "Ascending";
        const target = pivot.hierarchies.getItem(name).fields.getItem(name);
        let by = null;
        if (args.by) {
          const wanted = String(args.by).toLowerCase();
          by = shape.values.find((v) => v.name.toLowerCase() === wanted) ?? shape.values.find((v) => String(v.field ?? "").toLowerCase() === wanted);
          if (!by) throw new HostError(CODES.INVALID, `${shape.name} has no value “${args.by}” to sort by; its values are ${shape.values.map((v) => v.name).join(", ") || "none"}`);
          target.sortByValues(order, pivot.dataHierarchies.getItem(by.name));
        } else {
          target.sortByLabels(order);
        }
        await ctx.sync();
        return { pivot: shape.name, sheet: shape.sheet, address: shape.address, field: name, order: args.order === "desc" ? "desc" : "asc", by: by?.name ?? "labels" };
      });
    },

    async "excel.filter_pivot"(args = {}) {
      return run(async (ctx) => {
        const pivot = await pivotOf(ctx, args);
        const shape = await describePivot(ctx, pivot);
        const name = fieldNamer(shape)(args.field);
        if (![...shape.rows, ...shape.columns, ...shape.filters].includes(name)) {
          throw new HostError(CODES.INVALID, `${name} is not in the rows, columns or filters of ${shape.name}; add it with update_pivot first`);
        }
        const items = (args.items ?? []).map(String);
        const target = pivot.hierarchies.getItem(name).fields.getItem(name);
        if (items.length) target.applyFilter({ manualFilter: { selectedItems: items } });
        else target.clearAllFilters();
        await ctx.sync();
        return { pivot: shape.name, sheet: shape.sheet, address: shape.address, field: name, showing: items.length ? items : "all" };
      });
    },

    // ─────────────────────────────────────────── rules, filters, tracing
    async "excel.insert_columns"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const cols = await wholeColumns(ctx, ws, args.address, args.count);
        cols.range.insert("Right");
        await ctx.sync();
        return { sheet: ws.name, address: args.address, inserted: cols.count };
      });
    },

    async "excel.delete_columns"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const cols = await wholeColumns(ctx, ws, args.address, args.count);
        cols.range.delete("Left");
        await ctx.sync();
        return { sheet: ws.name, address: args.address, deleted: cols.count };
      });
    },

    async "excel.conditional_format"(args = {}) {
      const rule = args.rule;
      // A rule's colours are normalised before the rule is added: "0277BD" is a colour, and
      // "blue" is not, and Excel would have accepted neither silently.
      const fill = normaliseColour(args.fill, "fill") ?? "#FFC7CE";
      const fontColour = normaliseColour(args.font_color, "font_color");
      // A rule's operand is a formula as text: "=100", "=0.15" for "15%", "=AVERAGE(...)", or ="Closed" for text.
      const operand = (v) => {
        const s = String(v).trim();
        if (s.startsWith("=")) return s;
        if (/^-?\d+(?:\.\d+)?%$/.test(s)) return `=${Number(s.slice(0, -1)) / 100}`;
        return s !== "" && Number.isFinite(Number(s)) ? `=${Number(s)}` : `="${String(v).replace(/"/g, '""')}"`;
      };
      const paint = (format) => {
        format.fill.color = fill;
        if (fontColour) format.font.color = fontColour;
      };
      const needsValue = ["greater_than", "less_than", "between", "equal_to", "contains_text"];
      if (needsValue.includes(rule) && (args.value === undefined || args.value === null || args.value === "")) {
        throw new HostError(CODES.INVALID, `${rule} needs a value to compare with`);
      }
      if (rule === "between" && (args.value2 === undefined || args.value2 === null || args.value2 === "")) {
        throw new HostError(CODES.INVALID, "between needs value and value2");
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const formats = ws.getRange(args.address).conditionalFormats;
        const operators = { greater_than: "GreaterThan", less_than: "LessThan", equal_to: "EqualTo", between: "Between" };
        if (operators[rule]) {
          const cf = formats.add("CellValue");
          paint(cf.cellValue.format);
          cf.cellValue.rule = { formula1: operand(args.value), ...(rule === "between" ? { formula2: operand(args.value2) } : {}), operator: operators[rule] };
        } else if (rule === "contains_text") {
          const cf = formats.add("ContainsText");
          paint(cf.textComparison.format);
          cf.textComparison.rule = { operator: "Contains", text: String(args.value) };
        } else if (rule === "top" || rule === "bottom") {
          const cf = formats.add("TopBottom");
          paint(cf.topBottom.format);
          cf.topBottom.rule = { rank: Math.max(1, Math.round(Number(args.value ?? 10))), type: rule === "top" ? "TopItems" : "BottomItems" };
        } else if (rule === "duplicates" || rule === "above_average" || rule === "below_average") {
          const cf = formats.add("PresetCriteria");
          paint(cf.preset.format);
          const criterion = { duplicates: "DuplicateValues", above_average: "AboveAverage", below_average: "BelowAverage" }[rule];
          cf.preset.rule = { criterion };
        } else if (rule === "custom_formula") {
          const raw = String(args.formula ?? args.value ?? "").trim();
          if (!raw) throw new HostError(CODES.INVALID, "custom_formula needs a formula, e.g. '=C2<AVERAGE($C$2:$C$100)'");
          const cf = formats.add("Custom");
          paint(cf.custom.format);
          cf.custom.rule.formula = raw.startsWith("=") ? raw : `=${raw}`;
        } else if (rule === "color_scale") {
          const cf = formats.add("ColorScale");
          cf.colorScale.criteria = {
            minimum: { formula: null, type: "LowestValue", color: "#F8696B" },
            midpoint: { formula: "50", type: "Percent", color: "#FFEB84" },
            maximum: { formula: null, type: "HighestValue", color: "#63BE7B" },
          };
        } else if (rule === "data_bar") {
          formats.add("DataBar");
        } else {
          throw new HostError(CODES.INVALID, `${rule} is not a rule this add-in can add`);
        }
        await ctx.sync();
        return { sheet: ws.name, address: args.address, rule };
      });
    },

    async "excel.list_conditional_formats"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = args.address ? ws.getRange(args.address) : ws.getUsedRangeOrNullObject();
        if (!args.address) {
          range.load("isNullObject");
          await ctx.sync();
          if (range.isNullObject) return { sheet: ws.name, rules: [] };
        }
        const formats = range.conditionalFormats;
        formats.load("items/type,items/priority");
        await ctx.sync();
        return { sheet: ws.name, rules: formats.items.map((f, index) => ({ index, type: f.type, priority: f.priority })) };
      });
    },

    async "excel.clear_conditional_formats"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.getRange(args.address).conditionalFormats.clearAll();
        await ctx.sync();
        return { sheet: ws.name, address: args.address, cleared: true };
      });
    },

    async "excel.data_validation"(args = {}) {
      const type = args.type;
      const bounds = () => {
        const hasMin = args.min !== undefined && args.min !== null;
        const hasMax = args.max !== undefined && args.max !== null;
        if (!hasMin && !hasMax) throw new HostError(CODES.INVALID, `${type} needs min, max or both`);
        if (hasMin && hasMax) return { formula1: args.min, formula2: args.max, operator: "Between" };
        return hasMin ? { formula1: args.min, operator: "GreaterThanOrEqualTo" } : { formula1: args.max, operator: "LessThanOrEqualTo" };
      };
      let rule = null;
      if (type === "list") {
        const values = (args.values ?? []).map((v) => String(v));
        if (!values.length) throw new HostError(CODES.INVALID, "a list needs its values");
        // The source is one comma-separated string, so a choice cannot contain a comma.
        const bad = values.find((v) => v.includes(","));
        if (bad) throw new HostError(CODES.INVALID, `“${bad}” contains a comma, which a drop-down list cannot hold; put the choices in cells and name that range instead`);
        rule = { list: { inCellDropDown: true, source: values.join(",") } };
      } else if (type === "whole_number") rule = { wholeNumber: bounds() };
      else if (type === "decimal") rule = { decimal: bounds() };
      else if (type === "text_length") rule = { textLength: bounds() };
      else if (type !== "clear") throw new HostError(CODES.INVALID, `${type} is not a kind of validation this add-in can set`);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const validation = ws.getRange(args.address).dataValidation;
        if (type === "clear") validation.clear();
        else {
          validation.rule = rule;
          if (args.error_message) validation.errorAlert = { message: String(args.error_message), showAlert: true, style: "Stop", title: "Not allowed here" };
        }
        await ctx.sync();
        return { sheet: ws.name, address: args.address, validation: type };
      });
    },

    async "excel.filter"(args = {}) {
      if (!args.clear && !args.address) throw new HostError(CODES.INVALID, "filter needs the range to filter, header row included");
      const values = Array.isArray(args.values) ? args.values.map((v) => String(v)) : [];
      if (!args.clear && !values.length && !args.criterion) throw new HostError(CODES.INVALID, "filter needs values or a criterion such as \">100\"");
      const ref = resolveRef(args.sheet, args.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        if (args.clear) {
          ws.autoFilter.remove();
          if (ws.tables) {
            ws.tables.load("items/name");
            await ctx.sync();
            for (const table of ws.tables.items) table.clearFilters?.();
          }
          await ctx.sync();
          return { sheet: ws.name, filtered: false };
        }
        const column = Math.max(1, Number(args.column ?? 1));
        const criteria = values.length ? { filterOn: "Values", values } : { filterOn: "Custom", criterion1: String(args.criterion) };
        try {
          ws.autoFilter.apply(ws.getRange(ref.address), column - 1, criteria);
          await ctx.sync();
          return { sheet: ws.name, address: ref.address, column, filtered: true, showing: values.length ? values : args.criterion };
        } catch (err) {
          // Worksheet AutoFilter.apply rejects ranges that overlap an Excel Table;
          // fall back to filtering the overlapping table's column directly.
          const hit = await tableOverlapping(ctx, ws, ref.address);
          if (!hit) throw err;
          const colIdx = parseRange(bareAddress(ref.address)).start.col - hit.bounds.start.col + (column - 1);
          const tableCols = hit.bounds.end.col - hit.bounds.start.col + 1;
          if (colIdx < 0 || colIdx >= tableCols) {
            throw new HostError(CODES.BOUNDS, `column ${column} is outside table “${hit.table.name}” (${hit.address})`);
          }
          hit.table.columns.getItemAt(colIdx).filter.apply(criteria);
          await ctx.sync();
          return { sheet: ws.name, address: ref.address, table: hit.table.name, column, filtered: true, showing: values.length ? values : args.criterion };
        }
      });
    },

    async "excel.find_errors"(args = {}) {
      const max = Math.min(Number(args.max ?? 50), 200);
      const names = args.sheet ? [args.sheet] : (await impl["excel.list_sheets"]()).sheets.filter((s) => s.used_range).map((s) => s.name);
      const errors = [];
      let truncated = false;
      for (const name of names) {
        if (errors.length >= max) break;
        const used = await usedRangeOf(name);
        if (!used) continue;
        const data = await impl["excel.read_range"]({ sheet: name, address: used, include_formulas: true });
        if (data.truncated) truncated = true;
        const formulaAt = new Map((data.formulas ?? []).map((f) => [f.cell, f.formula]));
        const start = parseRange(data.address).start;
        for (let r = 0; r < data.values.length && errors.length < max; r++) {
          for (let c = 0; c < data.values[r].length && errors.length < max; c++) {
            const v = data.values[r][c];
            if (typeof v !== "string" || !ERROR_VALUE.test(v)) continue;
            const cell = formatCell({ row: start.row + r, col: start.col + c });
            errors.push({ sheet: data.sheet, cell, error: v, formula: formulaAt.get(cell) ?? null, anchor: excelAnchor(data.sheet, cell) });
          }
        }
      }
      return { errors, sheets_searched: names.length, ...(truncated ? { note: "a sheet was too large to read whole; errors beyond the part read are not listed" } : {}) };
    },

    async "excel.trace"(args = {}) {
      const direction = args.direction === "dependents" ? "dependents" : "precedents";
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const cell = ws.getRange(args.cell);
        cell.load(["formulas", "values"]);
        await ctx.sync();
        const formula = cell.formulas?.[0]?.[0];
        const isFormula = typeof formula === "string" && formula.startsWith("=");

        // Excel knows the answer exactly (it follows names and structured references);
        // where the build has no API for it, precedents can still be read off the formula.
        let refs = null;
        const method = direction === "dependents" ? "getDirectDependents" : "getDirectPrecedents";
        if (typeof cell[method] === "function") {
          try {
            const areas = cell[method]();
            areas.load("addresses");
            await ctx.sync();
            refs = parseAreaAddresses(areas.addresses, ws.name);
          } catch {
            refs = direction === "dependents" ? [] : null; // "nothing depends on this" arrives as an error
          }
        }
        if (refs === null) {
          if (direction === "dependents") throw new HostError(CODES.UNSUPPORTED, "finding what depends on a cell needs ExcelApi 1.13; search for the cell's address in formulas instead");
          refs = isFormula ? formulaReferences(formula, ws.name) : [];
        }

        const shown = refs.slice(0, 12);
        const ranges = shown.map((ref) => {
          const range = ctx.workbook.worksheets.getItem(ref.sheet).getRange(ref.address);
          range.load(["rowCount", "columnCount"]);
          return range;
        });
        await ctx.sync();
        // Clamp large/whole-column precedent ranges (e.g. SUM(Data!B:B)) to 5×5 before
        // loading values/formulas so tracing never OOMs Excel on 1M-cell columns.
        const slices = ranges.map((range) => {
          const rows = Math.min(range.rowCount, 5);
          const cols = Math.min(range.columnCount, 5);
          const target = range.rowCount > 5 || range.columnCount > 5
            ? range.getCell(0, 0).getResizedRange(rows - 1, cols - 1)
            : range;
          target.load(["values", "formulas"]);
          return target;
        });
        await ctx.sync();
        const cells = shown.map((ref, i) => {
          const range = ranges[i];
          const slice = slices[i];
          const single = range.rowCount * range.columnCount === 1;
          const f = slice.formulas?.[0]?.[0];
          return {
            ref: `${ref.sheet}!${ref.address}`,
            anchor: excelAnchor(ref.sheet, ref.address),
            ...(single
              ? { value: slice.values[0][0], ...(typeof f === "string" && f.startsWith("=") ? { formula: f } : {}) }
              : { cells: range.rowCount * range.columnCount, first_values: slice.values.slice(0, 5).map((row) => row.slice(0, 5)) }),
          };
        });
        return {
          sheet: ws.name,
          cell: args.cell,
          value: cell.values?.[0]?.[0],
          formula: isFormula ? formula : null,
          direction,
          cells,
          ...(refs.length > shown.length ? { note: `${refs.length - shown.length} more not shown` } : {}),
          ...(direction === "precedents" && !isFormula ? { note: "this cell holds a value, not a formula, so it reads nothing" } : {}),
        };
      });
    },

    /**
     * Goal seek without a goal-seek API: iterate on a hidden scratch sheet and
     * propose the resulting input value as an ordinary write.
     */
    async "excel.goal_seek"(args = {}) {
      const tolerance = args.tolerance ?? 1e-6;
      const goal = Number(args.to_value);
      const setRef = resolveRef(args.sheet, args.set_cell);
      const changeRef = resolveRef(args.sheet, args.by_changing);
      const setup = await describeTarget(setRef.sheet, setRef.address, null, { resize: false });
      const targetSheet = setup.sheet;
      const changeSetup = changeRef.sheet && changeRef.sheet !== targetSheet
        ? await describeTarget(changeRef.sheet, changeRef.address, null, { resize: false })
        : { sheet: targetSheet, address: changeRef.address };
      const changeSheet = changeSetup.sheet;
      const readTarget = () =>
        run(async (ctx) => {
          const ws = ctx.workbook.worksheets.getItem(targetSheet);
          const t = ws.getRange(setRef.address);
          t.load(["values", "formulas"]);
          await ctx.sync();
          return { value: t.values?.[0]?.[0], formula: t.formulas?.[0]?.[0] };
        });

      const initial = await readTarget();
      if (typeof initial.formula !== "string" || !initial.formula.startsWith("=")) {
        throw new HostError(CODES.INVALID, `${args.set_cell} does not contain a formula, so there is nothing to solve`);
      }
      const input = await impl["excel.read_range"]({ sheet: changeSheet, address: changeRef.address, include_formulas: true });
      if (input.formulas?.length) {
        throw new HostError(CODES.INVALID, `${args.by_changing} contains a formula (${input.formulas[0].formula}); goal_seek can only vary a plain input cell`);
      }
      const original = Number(input.values?.[0]?.[0] ?? 0);

      const f = (x) =>
        run(async (ctx) => {
          ctx.workbook.worksheets.getItem(changeSheet).getRange(changeRef.address).values = [[x]];
          ctx.workbook.application?.calculate?.("Full");
          await ctx.sync();
          const t = ctx.workbook.worksheets.getItem(targetSheet).getRange(setRef.address);
          t.load("values");
          await ctx.sync();
          const v = t.values?.[0]?.[0];
          return typeof v === "number" && Number.isFinite(v) ? v : Number.NaN;
        });

      const initVal = typeof initial.value === "number" && Number.isFinite(initial.value) ? initial.value : Number.NaN;
      let best = { x: original, y: initial.value, err: Number.isFinite(initVal) ? Math.abs(initVal - goal) : Infinity };
      let solved = false;
      try {
        // 1. Bracket the solution by widening around the current value.
        // Domain-restricted formulas (SQRT, LN, IRR, PMT) return #NUM!/#DIV/0! (NaN) on
        // out-of-domain probes; only finite probes advance or form a valid bracket.
        let a = original;
        let b = original;
        let fa = await f(a);
        let fb = fa;
        const bracketed = () => Number.isFinite(fa) && Number.isFinite(fb) && (fa - goal) * (fb - goal) <= 0;
        let step = Math.max(Math.abs(original), 1) * 0.5;
        for (let i = 0; i < 20 && !bracketed(); i++) {
          const lo = original - step;
          const hi = original + step;
          const flo = await f(lo);
          const fhi = await f(hi);
          if (Number.isFinite(flo)) {
            if (!Number.isFinite(fb)) { b = lo; fb = flo; }
            a = lo;
            fa = flo;
          }
          if (Number.isFinite(fhi)) {
            if (!Number.isFinite(fa)) { a = hi; fa = fhi; }
            b = hi;
            fb = fhi;
          }
          step *= 2;
        }
        if (!bracketed()) {
          throw new HostError(CODES.INVALID, `goal seek could not bracket a solution for ${args.set_cell} = ${goal} within ±${step}`);
        }
        // Check bracket endpoints before bisecting so an exact hit converges immediately.
        if (Math.abs(fa - goal) < best.err) best = { x: a, y: fa, err: Math.abs(fa - goal) };
        if (Math.abs(fb - goal) < best.err) best = { x: b, y: fb, err: Math.abs(fb - goal) };
        // 2. Bisect
        for (let i = 0; i < 32 && best.err > tolerance; i++) {
          const m = (a + b) / 2;
          const fm = await f(m);
          if (!Number.isFinite(fm)) break;
          const err = Math.abs(fm - goal);
          if (err < best.err) best = { x: m, y: fm, err };
          if (err <= tolerance) break;
          if ((fa - goal) * (fm - goal) <= 0) { b = m; fb = fm; } else { a = m; fa = fm; }
        }
        solved = Number.isFinite(best.y) && best.err <= Math.max(tolerance * 1000, 1e-4);
      } finally {
        // The search tries many values in the input cell. Leave the answer there if one
        // was found — that is what "goal seek" means, and undo puts the old value back —
        // and the original value if not, so a failed search changes nothing.
        await run(async (ctx) => {
          ctx.workbook.worksheets.getItem(changeSheet).getRange(changeRef.address).values = [[solved ? best.x : original]];
          ctx.workbook.application?.calculate?.("Full");
          await ctx.sync();
        });
      }
      if (!solved) {
        throw new HostError(CODES.INVALID, `goal seek did not converge: best ${args.set_cell} = ${best.y} (target ${goal}); ${args.by_changing} is unchanged`);
      }
      return {
        method: "bisection",
        sheet: targetSheet,
        set_cell: args.set_cell,
        by_changing: args.by_changing,
        solution: best.x,
        was: original,
        achieved: best.y,
        residual: best.err,
      };
    },

    // ── moved here from index.js: used in some sessions, never needed to open the pane

    async "excel.read_format"(args = {}) {
      guardAddress(args.address);
      const ref = resolveRef(args.sheet, args.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.load(["address", "numberFormat"]);
        const fmt = range.format;
        fmt.load(["horizontalAlignment", "verticalAlignment", "wrapText"]);
        const font = fmt.font;
        font.load(["bold", "italic", "color", "size", "name"]);
        const fill = fmt.fill;
        fill.load(["color"]);
        await ctx.sync();
        return {
          sheet: ws.name,
          address: bareAddress(range.address),
          format: {
            bold: font.bold,
            italic: font.italic,
            fontColor: font.color,
            fontSize: font.size,
            fontName: font.name,
            fill: fill.color,
            numberFormat: range.numberFormat,
            wrapText: fmt.wrapText,
            horizontalAlignment: fmt.horizontalAlignment,
            verticalAlignment: fmt.verticalAlignment,
          },
        };
      });
    },

    async "excel.read_table"(args = {}) {
      return run(async (ctx) => {
        const { table } = await tableOf(ctx, args);
        table.load(["name", "showHeaders", "worksheet/name"]);
        const body = table.getDataBodyRange();
        body.load(["address", "values", "rowCount"]);
        await ctx.sync();
        let headers = null;
        if (table.showHeaders !== false) {
          try {
            const hr = table.getHeaderRowRange();
            hr.load("values");
            await ctx.sync();
            headers = hr.values?.[0] ?? null;
          } catch {
            headers = null;
          }
        }
        const max = Math.min(args.max_rows ?? 100, LIMITS.tableRows);
        return {
          table: table.name,
          sheet: table.worksheet?.name ?? args.sheet ?? null,
          address: bareAddress(body.address),
          ...(headers ? { headers } : {}),
          rows: body.rowCount,
          values: body.values.slice(0, max),
          truncated: body.rowCount > max,
        };
      });
    },

    async "excel.list_charts"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const charts = ws.charts;
        charts.load("items/name,items/chartType");
        await ctx.sync();
        return { sheet: ws.name, charts: charts.items.map((c) => ({ name: c.name, chart_type: c.chartType })) };
      });
    },

    async "excel.list_comments"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const comments = ws.comments;
        comments.load("items/content,items/authorName,items/resolved,items/replies/items/content,items/replies/items/authorName");
        await ctx.sync();
        // Where a comment sits is a method, not a property: ask for each one's range.
        const places = comments.items.map((c) => {
          const at = c.getLocation();
          at.load("address");
          return at;
        });
        await ctx.sync();
        return {
          sheet: ws.name,
          comments: comments.items.map((c, i) => {
            const replies = (c.replies?.items ?? []).map((r) => ({ text: r.content, author: r.authorName }));
            return {
              cell: bareAddress(places[i].address),
              text: c.content,
              author: c.authorName,
              resolved: Boolean(c.resolved),
              ...(replies.length ? { replies } : {}),
            };
          }),
        };
      });
    },

    async "excel.read_workbook_stats"() {
      const sheets = await impl["excel.list_sheets"]();
      let cells = 0;
      let tables = 0;
      let charts = 0;
      for (const s of sheets.sheets) {
        cells += s.rows * s.cols;
        try {
          tables += (await impl["excel.list_tables"]({ sheet: s.name })).tables.length;
        } catch { /* not supported in this build */ }
        try {
          charts += (await impl["excel.list_charts"]({ sheet: s.name })).charts.length;
        } catch { /* ignore */ }
      }
      return { sheets: sheets.sheets.length, cells, tables, charts };
    },

    async "excel.append_columns"(args = {}) {
      const rows = Array.isArray(args.values) ? args.values.length : 1;
      const matrix = toMatrix(args.values, rows, widthOf(Array.isArray(args.values) ? args.values : [args.values]));
      const withHeaders = Array.isArray(args.headers) && args.headers.length ? [args.headers, ...matrix] : matrix;
      const used = await usedRangeOf(args.sheet);
      const startCol = used ? parseRange(used).end.col + 1 : 1;
      const address = `${numberToColumn(startCol)}1`;
      const res = await impl["excel.write_range"]({ sheet: args.sheet, address, values: withHeaders });
      return { ...res, appended: widthOf(withHeaders), first_column: numberToColumn(startCol), rows: withHeaders.length };
    },

    async "excel.move_range"(args = {}) {
      const srcRef = resolveRef(args.sheet, args.source);
      const dstRef = resolveRef(args.dest_sheet ?? srcRef.sheet, args.dest);
      return run(async (ctx) => {
        const src = sheetOf(ctx, srcRef.sheet);
        const source = src.getRange(srcRef.address);
        source.load(["address", "rowIndex", "columnIndex", "rowCount", "columnCount"]);
        const destSheet = dstRef.sheet ? sheetOf(ctx, dstRef.sheet) : src;
        await ctx.sync();
        // Prefer native moveTo (ExcelApi 1.9): atomic on overlapping ranges, moves formats
        // cleanly, and updates formula references.
        const destRect = parseRange(dstRef.address);
        const dest = destSheet.getRangeByIndexes(
          destRect.start.row - 1,
          destRect.start.col - 1,
          source.rowCount,
          source.columnCount,
        );
        if (typeof source.moveTo === "function") {
          source.moveTo(dest);
        } else {
          dest.copyFrom(source, "All");
          const sameSheet = destSheet.name === src.name;
          const sr1 = source.rowIndex;
          const sc1 = source.columnIndex;
          const sr2 = sr1 + source.rowCount - 1;
          const sc2 = sc1 + source.columnCount - 1;
          const dr1 = destRect.start.row - 1;
          const dc1 = destRect.start.col - 1;
          const dr2 = dr1 + source.rowCount - 1;
          const dc2 = dc1 + source.columnCount - 1;
          const overlaps = sameSheet && sr1 <= dr2 && dr1 <= sr2 && sc1 <= dc2 && dc1 <= sc2;
          if (!overlaps) {
            source.clear("All");
          } else {
            // Clear only non-overlapping source cells so moved cells in the intersection survive.
            for (let r = sr1; r <= sr2; r++) {
              for (let c = sc1; c <= sc2; c++) {
                if (r < dr1 || r > dr2 || c < dc1 || c > dc2) {
                  src.getRangeByIndexes(r, c, 1, 1).clear("All");
                }
              }
            }
          }
        }
        dest.load("address");
        await ctx.sync();
        return { from: bareAddress(source.address), to: bareAddress(dest.address), sheet: destSheet.name };
      });
    },

    async "excel.copy_range"(args = {}) {
      if (!args.source || !args.dest) {
        throw new HostError(CODES.INVALID, 'copy_range needs both source and dest addresses, e.g. source: "A1:B10", dest: "D1"');
      }
      const srcRef = resolveRef(args.sheet, args.source);
      const dstRef = resolveRef(args.dest_sheet ?? srcRef.sheet, args.dest);
      return run(async (ctx) => {
        const src = sheetOf(ctx, srcRef.sheet);
        const srcRange = src.getRange(srcRef.address);
        srcRange.load(["address", "rowCount", "columnCount"]);
        const destSheet = dstRef.sheet ? sheetOf(ctx, dstRef.sheet) : src;
        await ctx.sync();
        // copyFrom needs a destination of the source's shape: "copy B2:B3 to D2" means a
        // 2×1 block starting at D2, not the single cell D2.
        const anchor = parseRange(dstRef.address);
        const dest = destSheet.getRangeByIndexes(anchor.start.row - 1, anchor.start.col - 1, srcRange.rowCount, srcRange.columnCount);
        dest.copyFrom(srcRange, "All");
        dest.load("address");
        await ctx.sync();
        return { from: bareAddress(srcRange.address), to: bareAddress(dest.address), sheet: destSheet.name };
      });
    },

    async "excel.autofit"(args = {}) {
      await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = args.address ? ws.getRange(args.address) : ws.getUsedRangeOrNullObject();
        if (!args.address) {
          range.load("isNullObject");
          await ctx.sync();
          if (range.isNullObject) return; // an empty sheet has nothing to fit
        }
        if (args.dimension === "rows") range.format.autofitRows();
        else range.format.autofitColumns();
        await ctx.sync();
      });
      return { sheet: args.sheet ?? "active", resized: args.dimension ?? "columns" };
    },

    async "excel.resize"(args = {}) {
      await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address);
        if (args.column_width) range.format.columnWidth = args.column_width;
        if (args.row_height) range.format.rowHeight = args.row_height;
        await ctx.sync();
      });
      return { sheet: args.sheet ?? "active", address: args.address };
    },

    async "excel.rename_sheet"(args = {}) {
      guardSheetName(args.new_name, { required: true });
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.name = args.new_name;
        await ctx.sync();
        return { from: args.sheet, to: args.new_name };
      });
    },

    async "excel.delete_sheet"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.delete();
        await ctx.sync();
        return { deleted: args.sheet };
      });
    },

    async "excel.insert_rows"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const rows = await wholeRows(ctx, ws, args.address, args.count);
        rows.range.insert("Down");
        await ctx.sync();
        return { sheet: ws.name, address: args.address, inserted: rows.count };
      });
    },

    async "excel.delete_rows"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const rows = await wholeRows(ctx, ws, args.address, args.count);
        rows.range.delete("Up");
        await ctx.sync();
        return { sheet: ws.name, address: args.address, deleted: rows.count };
      });
    },

    async "excel.create_table"(args = {}) {
      const hasHeaders = asBoolean(args.has_headers, "has_headers") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address);
        const table = ws.tables.add(range, hasHeaders);
        if (args.name) table.name = args.name;
        table.load("name");
        await ctx.sync();
        return { sheet: ws.name, table: table.name, address: args.address };
      });
    },

    async "excel.delete_table"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.tables.getItem(args.table).delete();
        await ctx.sync();
        return { deleted: args.table };
      });
    },

    async "excel.sort_range"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "sort_range needs an address to sort, e.g. A1:D50");
      guardAddress(args.address);
      const keys = Array.isArray(args.keys) ? args.keys : [];
      if (!keys.length) {
        throw new HostError(CODES.INVALID, "sort_range needs keys: [{ column: 2, ascending: true }] — column numbers count from 1 inside the range");
      }
      const hasHeader = asBoolean(args.has_header, "has_header") ?? true;
      const fields = keys.map((k) => ({
        key: Math.max(0, Number(k.column ?? 1) - 1),
        ascending: asBoolean(k.ascending, "ascending") ?? true,
      }));
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address);
        // The catalogue counts columns from 1 within the range; Excel counts from 0.
        range.sort.apply(fields, false, hasHeader);
        await ctx.sync();
        return { sheet: ws.name, address: args.address, sorted_by: fields.length };
      });
    },

    async "excel.freeze_panes"(args = {}) {
      const freeze = asBoolean(args.freeze, "freeze") ?? true;
      const addr = args.address ?? "A2";
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        if (freeze) {
          const { row, col } = parseRange(addr).start;
          // Excel's freezeAt(A2) freezes BOTH row 1 and column A in desktop builds;
          // freezeRows / freezeColumns freeze only the intended axis cleanly.
          if (col === 1 && row > 1 && typeof ws.freezePanes.freezeRows === "function") {
            ws.freezePanes.freezeRows(row - 1);
          } else if (row === 1 && col > 1 && typeof ws.freezePanes.freezeColumns === "function") {
            ws.freezePanes.freezeColumns(col - 1);
          } else {
            ws.freezePanes.freezeAt(ws.getRange(addr));
          }
        } else {
          ws.freezePanes.unfreeze();
        }
        await ctx.sync();
        return { sheet: ws.name, frozen: freeze, at: freeze ? addr : null };
      });
    },

    async "excel.set_named_range"(args = {}) {
      guardDefinedName(args.name);
      const ref = resolveRef(args.sheet, args.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const existing = ctx.workbook.names.getItemOrNullObject(args.name);
        existing.load("isNullObject");
        await ctx.sync();
        if (!existing.isNullObject) {
          // A name's formula is text: quote the sheet and keep absolute $ refs so Excel
          // does not treat an updated defined name as relative to the evaluating cell.
          existing.formula = `=${quoteSheet(ws.name)}!${toAbsoluteAddress(ref.address)}`;
          await ctx.sync();
          return { name: args.name, sheet: ws.name, address: ref.address, updated: true };
        }
        ctx.workbook.names.add(args.name, ws.getRange(ref.address));
        await ctx.sync();
        return { name: args.name, sheet: ws.name, address: ref.address };
      });
    },

    async "excel.delete_named_range"(args = {}) {
      guardDefinedName(args.name);
      return run(async (ctx) => {
        ctx.workbook.names.getItem(args.name).delete();
        await ctx.sync();
        return { deleted: args.name };
      });
    },

    async "excel.create_chart"(args = {}) {
      // "column", "pie", "columnClustered" — whatever the model wrote, Excel gets a ChartType.
      const type = chartType(args.chart_type);
      const srcRef = resolveRef(args.sheet, args.source);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const srcSheet = srcRef.sheet && srcRef.sheet !== args.sheet ? sheetOf(ctx, srcRef.sheet) : ws;
        const source = srcSheet.getRange(srcRef.address);
        const chart = ws.charts.add(type, source, "Auto");
        if (args.title) {
          chart.title.visible = true;
          chart.title.text = args.title;
        }
        if (typeof args.left === "number") chart.left = args.left;
        if (typeof args.top === "number") chart.top = args.top;
        if (typeof args.width === "number") chart.width = args.width;
        if (typeof args.height === "number") chart.height = args.height;
        chart.load(["name", "chartType"]);
        await ctx.sync();
        return { sheet: ws.name, chart: chart.name, chart_type: chart.chartType, title: args.title ?? null };
      });
    },

    async "excel.delete_chart"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.charts.getItem(args.chart).delete();
        await ctx.sync();
        return { deleted: args.chart };
      });
    },

    async "excel.delete_comment"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const comment = await commentOn(ctx, ws, args.cell);
        comment.delete();
        await ctx.sync();
        return { cell: args.cell, deleted: true };
      });
    },

    async "excel.add_comment"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const comment = ctx.workbook.comments.add(ws.getRange(args.cell), args.text);
        comment.load("content");
        await ctx.sync();
        return { sheet: ws.name, cell: args.cell, comment: comment.content };
      });
    },

    async "excel.respond_to_comment"(args = {}) {
      const resolve = asBoolean(args.resolve, "resolve") ?? false;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const target = await commentOn(ctx, ws, args.cell);
        if (args.text) target.replies.add(args.text);
        if (resolve) target.resolved = true;
        await ctx.sync();
        return { cell: args.cell, replied: Boolean(args.text), resolved: resolve };
      });
    },

    // ── power-user & audit verbs beyond standard Office add-ins

    async "excel.set_borders"(args = {}) {
      guardAddress(args.address);
      const preset = String(args.preset ?? "").toLowerCase();
      if (!["grid", "box", "underline", "total", "none"].includes(preset)) {
        throw new HostError(CODES.INVALID, `unknown border preset “${args.preset}”; use grid, box, underline, total, or none`);
      }
      const WEIGHTS = { hairline: "Hairline", thin: "Thin", medium: "Medium", thick: "Thick" };
      const weight = WEIGHTS[String(args.weight ?? "Thin").toLowerCase()];
      if (!weight) throw new HostError(CODES.INVALID, `unknown border weight “${args.weight}”; use Hairline, Thin, Medium, or Thick`);
      const color = args.color ? normaliseColour(args.color, "color") : null;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address);
        range.load(["rowCount", "columnCount"]);
        await ctx.sync();
        const setEdge = (edge, style, w = weight) => {
          const b = range.format.borders.getItem(edge);
          b.style = style;
          if (style !== "None") {
            if (style !== "Double") b.weight = w;
            if (color) b.color = color;
          }
        };
        const outerEdges = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"];
        const applicable = [...outerEdges];
        if (range.rowCount > 1) applicable.push("InsideHorizontal");
        if (range.columnCount > 1) applicable.push("InsideVertical");
        if (preset === "none") {
          for (const e of applicable) setEdge(e, "None");
        } else if (preset === "grid") {
          for (const e of applicable) setEdge(e, "Continuous");
        } else if (preset === "box") {
          for (const e of outerEdges) setEdge(e, "Continuous");
        } else if (preset === "underline") {
          setEdge("EdgeBottom", "Continuous");
        } else if (preset === "total") {
          setEdge("EdgeTop", "Continuous", "Thin");
          setEdge("EdgeBottom", "Double");
        }
        await ctx.sync();
        return { sheet: ws.name, address: args.address, preset };
      });
    },

    async "excel.set_page_setup"(args = {}) {
      const PAPERS = { letter: "Letter", a4: "A4", legal: "Legal", tabloid: "Tabloid", a3: "A3" };
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const ps = ws.pageLayout;
        if (args.orientation) {
          const o = String(args.orientation).toLowerCase();
          if (o !== "landscape" && o !== "portrait") throw new HostError(CODES.INVALID, `orientation must be landscape or portrait, got “${args.orientation}”`);
          ps.orientation = o === "landscape" ? "Landscape" : "Portrait";
        }
        if (args.paper_size) {
          const p = PAPERS[String(args.paper_size).toLowerCase()];
          if (!p) throw new HostError(CODES.INVALID, `unsupported paper_size “${args.paper_size}”; use Letter, A4, Legal, Tabloid, or A3`);
          ps.paperSize = p;
        }
        if (typeof args.print_gridlines === "boolean") ps.printGridlines = args.print_gridlines;
        if (args.print_title_rows) {
          const rawRows = String(args.print_title_rows).trim();
          const normRows = /^\d+$/.test(rawRows) ? `${rawRows}:${rawRows}` : rawRows;
          ps.setPrintTitleRows(normRows);
        }
        if (args.fit_to_pages_wide !== undefined || args.fit_to_pages_tall !== undefined) {
          ps.zoom = {
            scale: null,
            horizontalFitToPages: args.fit_to_pages_wide ?? 0,
            verticalFitToPages: args.fit_to_pages_tall ?? 0,
          };
        }
        await ctx.sync();
        return { sheet: ws.name, orientation: args.orientation ?? null, fit_to_pages_wide: args.fit_to_pages_wide ?? null };
      });
    },

    async "excel.find_and_replace"(args = {}) {
      if (args.query === undefined || args.query === null || String(args.query) === "") {
        throw new HostError(CODES.INVALID, "find_and_replace requires a non-empty query string");
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const target = args.address ? ws.getRange(args.address) : ws.getUsedRangeOrNullObject(true);
        target.load("isNullObject,address");
        await ctx.sync();
        if (target.isNullObject) return { sheet: ws.name, replaced: 0 };
        const matchCase = asBoolean(args.match_case, "match_case") ?? false;
        const completeMatch = asBoolean(args.complete_match, "complete_match") ?? false;
        const count = target.replaceAll(String(args.query), String(args.replace ?? ""), {
          matchCase,
          completeMatch,
        });
        await ctx.sync();
        return { sheet: ws.name, address: bareAddress(target.address), replaced: count.value ?? 0 };
      });
    },

    async "excel.remove_duplicates"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "remove_duplicates needs an address covering the table or range, e.g. A1:D50");
      guardAddress(args.address);
      const hasHeader = asBoolean(args.has_header, "has_header") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address);
        range.load("columnCount,address");
        await ctx.sync();
        let cols;
        if (Array.isArray(args.columns) && args.columns.length) {
          cols = args.columns.map((c) => {
            const n = Number(c);
            if (!Number.isInteger(n) || n < 1 || n > range.columnCount) {
              throw new HostError(CODES.BOUNDS, `column ${c} is out of range (1..${range.columnCount}) for ${bareAddress(range.address)}`);
            }
            return n - 1;
          });
        } else {
          cols = Array.from({ length: range.columnCount }, (_, i) => i);
        }
        const res = range.removeDuplicates(cols, hasHeader);
        res.load(["removed", "uniqueRemaining"]);
        await ctx.sync();
        return { sheet: ws.name, address: bareAddress(range.address), removed: res.removed, remaining: res.uniqueRemaining };
      });
    },

    async "excel.set_tab_color"(args = {}) {
      const color = normaliseColour(args.color, "color") ?? "";
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("tabColor");
        await ctx.sync();
        const before = ws.tabColor ?? "";
        ws.tabColor = color;
        await ctx.sync();
        return { sheet: ws.name, color, before };
      });
    },

    async "excel.set_internal_link"(args = {}) {
      if (!args.cell) throw new HostError(CODES.INVALID, 'cell is the cell that receives the link, e.g. "A1"');
      guardAddress(args.cell);
      if (typeof args.target_sheet !== "string" || !args.target_sheet.trim()) {
        throw new HostError(CODES.INVALID, 'target_sheet is the sheet the link goes to, e.g. "Sheet2"');
      }
      const targetCell = bareAddress(args.target_cell ?? "A1");
      const targetRef = `${quoteSheet(args.target_sheet)}!${targetCell}`;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const cell = ws.getRange(args.cell);
        cell.hyperlink = {
          documentReference: targetRef,
          textToDisplay: String(args.label || args.target_sheet),
        };
        await ctx.sync();
        return { sheet: ws.name, cell: args.cell, target: targetRef };
      });
    },

    async "excel.group_rows"(args = {}) {
      const parsed = parseRange(args.address);
      if (parsed.entireColumn) throw new HostError(CODES.INVALID, `${args.address} is a column range; pass rows like "2:4" to group_rows`);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address).getEntireRow();
        if (args.ungroup) range.ungroup("ByRows");
        else range.group("ByRows");
        await ctx.sync();
        return { sheet: ws.name, address: args.address, grouped: !args.ungroup };
      });
    },

    async "excel.group_columns"(args = {}) {
      const parsed = parseRange(args.address);
      if (parsed.entireRow) throw new HostError(CODES.INVALID, `${args.address} is a row range; pass columns like "B:C" to group_columns`);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address).getEntireColumn();
        if (args.ungroup) range.ungroup("ByColumns");
        else range.group("ByColumns");
        await ctx.sync();
        return { sheet: ws.name, address: args.address, grouped: !args.ungroup };
      });
    },

    async "excel.inspect_formulas"(args = {}) {
      const VOLATILE = /\b(INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|CELL|INFO)\s*\(/i;
      // Match external workbook refs like '[Other.xlsx]Sheet1'!A1 or [Book2.xlsx]Sheet1!A1,
      // NOT Excel Table structured references like [@Qty] or Table1[Price].
      const EXTERNAL_BOOK = /\[[^\]\n]+\.(?:xlsx?|xlsm|xlsb|csv)\]|'\[[^\]\n]+\][^'\n]*'!/i;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const target = args.address ? ws.getRange(args.address) : ws.getUsedRangeOrNullObject(true);
        target.load("isNullObject,address,rowCount,columnCount");
        await ctx.sync();
        if (target.isNullObject) return { sheet: ws.name, cells: 0, formulas: 0, errors: [], volatile: [], hardcodedInFormulaCols: [], externalRefs: [] };

        const rCount = Math.min(target.rowCount, 200);
        const cCount = Math.min(target.columnCount, 40);
        const slice = target.getCell(0, 0).getResizedRange(rCount - 1, cCount - 1);
        slice.load("address,values,formulas,rowIndex,columnIndex");
        await ctx.sync();

        const r0 = slice.rowIndex ?? 0;
        const c0 = slice.columnIndex ?? 0;
        const cellAddr = (r, c) => `${numberToColumn(c0 + c + 1)}${r0 + r + 1}`;
        const errors = [];
        const volatile = [];
        const externalRefs = [];
        const colFormulaCounts = Array(cCount).fill(0);
        const colNumberCells = Array.from({ length: cCount }, () => []);
        let formulaCount = 0;

        for (let r = 0; r < slice.formulas.length; r += 1) {
          for (let c = 0; c < slice.formulas[r].length; c += 1) {
            const f = slice.formulas[r][c];
            const v = slice.values[r][c];
            const isF = typeof f === "string" && f.startsWith("=");
            if (isF) {
              formulaCount += 1;
              colFormulaCounts[c] += 1;
              if (VOLATILE.test(f)) volatile.push({ cell: cellAddr(r, c), formula: f });
              if (EXTERNAL_BOOK.test(f)) externalRefs.push({ cell: cellAddr(r, c), formula: f });
            } else if (typeof v === "number" && r > 0) {
              colNumberCells[c].push({ cell: cellAddr(r, c), value: v });
            }
            if (typeof v === "string" && ERROR_VALUE.test(v)) {
              errors.push({ cell: cellAddr(r, c), error: v, formula: isF ? f : null });
            }
          }
        }

        const hardcodedInFormulaCols = [];
        for (let c = 0; c < cCount; c += 1) {
          if (colFormulaCounts[c] >= 3 && colNumberCells[c].length > 0 && colNumberCells[c].length <= Math.ceil(colFormulaCounts[c] / 2)) {
            for (const item of colNumberCells[c].slice(0, 10)) hardcodedInFormulaCols.push(item);
          }
        }

        return {
          sheet: ws.name,
          address: bareAddress(slice.address),
          truncated: target.rowCount > rCount || target.columnCount > cCount,
          cells: rCount * cCount,
          formulas: formulaCount,
          errors: errors.slice(0, 30),
          volatile: volatile.slice(0, 20),
          externalRefs: externalRefs.slice(0, 20),
          hardcodedInFormulaCols: hardcodedInFormulaCols.slice(0, 20),
        };
      });
    },

    async "excel.summarize_column"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const target = args.address ? ws.getRange(args.address) : ws.getUsedRangeOrNullObject(true);
        target.load("isNullObject,address,rowCount,columnCount");
        await ctx.sync();
        if (target.isNullObject) return { sheet: ws.name, rows: 0, columns: [] };

        const rCount = Math.min(target.rowCount, 500);
        const cCount = Math.min(target.columnCount, 30);
        const slice = target.getCell(0, 0).getResizedRange(rCount - 1, cCount - 1);
        slice.load("address,values");
        await ctx.sync();

        const hasHeader = asBoolean(args.has_header, "has_header") ?? true;
        const headers = hasHeader ? slice.values[0] : Array.from({ length: cCount }, (_, i) => `Column ${i + 1}`);
        const dataRows = hasHeader ? slice.values.slice(1) : slice.values;
        const columns = [];

        for (let c = 0; c < cCount; c += 1) {
          const vals = dataRows.map((row) => row[c]);
          const nonEmpty = vals.filter((v) => v !== "" && v !== null && v !== undefined);
          const nums = nonEmpty.filter((v) => typeof v === "number" && Number.isFinite(v)).sort((a, b) => a - b);
          const freq = new Map();
          for (const v of nonEmpty) {
            const k = String(v);
            freq.set(k, (freq.get(k) ?? 0) + 1);
          }
          const col = {
            name: String(headers[c] || `Column ${c + 1}`),
            count: vals.length,
            non_empty: nonEmpty.length,
            missing: vals.length - nonEmpty.length,
            unique: freq.size,
          };
          if (nums.length > 0) {
            const n = nums.length;
            const sum = nums.reduce((a, b) => a + b, 0);
            const mean = sum / n;
            const variance = nums.reduce((a, x) => a + (x - mean) ** 2, 0) / n;
            const quantile = (q) => {
              const pos = q * (n - 1);
              const lo = Math.floor(pos);
              const hi = Math.ceil(pos);
              const val = nums[lo] + (nums[hi] - nums[lo]) * (pos - lo);
              return Math.round(val * 10000) / 10000;
            };
            col.numeric = {
              count: n,
              min: nums[0],
              p25: quantile(0.25),
              median: quantile(0.5),
              mean: Math.round(mean * 10000) / 10000,
              p75: quantile(0.75),
              max: nums[n - 1],
              stdev: Math.round(Math.sqrt(variance) * 10000) / 10000,
              sum: Math.round(sum * 10000) / 10000,
            };
          } else {
            col.top_values = [...freq.entries()]
              .sort((a, b) => b[1] - a[1])
              .slice(0, 5)
              .map(([value, count]) => ({ value, count }));
          }
          columns.push(col);
        }

        return {
          sheet: ws.name,
          address: bareAddress(slice.address),
          rows_profiled: dataRows.length,
          truncated: target.rowCount > rCount || target.columnCount > cCount,
          columns,
        };
      });
    },

    async "excel.insert_table_column"(args = {}) {
      return run(async (ctx) => {
        const { table } = await tableOf(ctx, args);
        table.load(["name", "worksheet/name"]);
        const col = table.columns.add(args.index ?? -1, null, String(args.name));
        col.load("name");
        await ctx.sync();
        const body = col.getDataBodyRange();
        body.load("rowCount");
        await ctx.sync();
        const rows = body.rowCount || 0;
        if (rows > 0 && (args.formula || Array.isArray(args.values))) {
          if (args.formula) {
            setFormulas(body, Array.from({ length: rows }, () => [String(args.formula)]));
          } else {
            body.values = Array.from({ length: rows }, (_, i) => [args.values[i] ?? ""]);
          }
          await ctx.sync();
        }
        return { sheet: table.worksheet?.name ?? args.sheet ?? null, table: table.name, column: col.name, rows };
      });
    },

    async "excel.toggle_table_totals"(args = {}) {
      const SUBTOTAL_FN = { sum: 109, average: 101, count: 103, min: 105, max: 104 };
      const escapeStructuredRef = (name) => String(name).replace(/(['[\]#@])/g, "'$1");
      return run(async (ctx) => {
        const { table } = await tableOf(ctx, args);
        table.load(["name", "worksheet/name"]);
        const show = asBoolean(args.show, "show") ?? true;
        table.showTotals = show;
        await ctx.sync();
        if (show && args.totals && typeof args.totals === "object") {
          for (const [colName, spec] of Object.entries(args.totals)) {
            const col = table.columns.getItemOrNullObject ? table.columns.getItemOrNullObject(colName) : table.columns.getItem(colName);
            if (table.columns.getItemOrNullObject) {
              col.load("isNullObject");
              await ctx.sync();
              if (col.isNullObject) throw new HostError(CODES.INVALID, `table ${table.name} has no column “${colName}”`);
            }
            const totalCell = col.getTotalRowRange();
            const fnCode = SUBTOTAL_FN[String(spec).toLowerCase()];
            if (fnCode) totalCell.formulas = [[`=SUBTOTAL(${fnCode},[${escapeStructuredRef(colName)}])`]];
            else totalCell.values = [[String(spec)]];
          }
          await ctx.sync();
        }
        return { sheet: table.worksheet?.name ?? args.sheet ?? null, table: table.name, show_totals: show };
      });
    },

    async "excel.set_table_style"(args = {}) {
      return run(async (ctx) => {
        const { table } = await tableOf(ctx, args);
        table.load(["name", "worksheet/name"]);
        if (args.style) table.style = String(args.style);
        if (typeof args.banded_rows === "boolean") table.showBandedRows = args.banded_rows;
        if (typeof args.banded_columns === "boolean") table.showBandedColumns = args.banded_columns;
        if (typeof args.filter_button === "boolean") table.showFilterButton = args.filter_button;
        await ctx.sync();
        return { sheet: table.worksheet?.name ?? args.sheet ?? null, table: table.name, style: args.style ?? null };
      });
    },

    async "excel.dependency_map"() {
      return run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        const list = sheets.items.slice(0, 20);
        const edgeCounts = new Map();
        const formulaTotals = {};
        const referenced = new Set();
        const referencing = new Set();

        for (const ws of list) {
          const used = ws.getUsedRangeOrNullObject(true);
          used.load(["isNullObject", "rowCount", "columnCount"]);
          await ctx.sync();
          if (used.isNullObject) {
            formulaTotals[ws.name] = 0;
            continue;
          }
          const rCount = Math.min(used.rowCount, 500);
          const cCount = Math.min(used.columnCount, 40);
          const slice = used.getCell(0, 0).getResizedRange(rCount - 1, cCount - 1);
          slice.load("formulas");
          await ctx.sync();
          let count = 0;
          for (const row of slice.formulas ?? []) {
            for (const f of row) {
              if (typeof f !== "string" || !f.startsWith("=")) continue;
              count += 1;
              for (const ref of formulaReferences(f)) {
                if (!ref.sheet || ref.sheet.toLowerCase() === ws.name.toLowerCase()) continue;
                const key = `${ws.name}\u0000${ref.sheet}`;
                edgeCounts.set(key, (edgeCounts.get(key) ?? 0) + 1);
                referencing.add(ws.name);
                referenced.add(ref.sheet);
              }
            }
          }
          formulaTotals[ws.name] = count;
        }

        const edges = [...edgeCounts.entries()]
          .map(([k, count]) => {
            const [from, to] = k.split("\u0000");
            return { from, to, references: count };
          })
          .sort((a, b) => b.references - a.references);

        const edgeSet = new Set(edges.map((e) => `${e.from}\u0000${e.to}`));
        const potentialCycles = [];
        for (const e of edges) {
          if (e.from < e.to && edgeSet.has(`${e.to}\u0000${e.from}`)) {
            potentialCycles.push([e.from, e.to]);
          }
        }
        const orphanSheets = list.map((w) => w.name).filter((n) => !referenced.has(n) && !referencing.has(n));
        return {
          sheets_scanned: list.length,
          truncated: sheets.items.length > list.length,
          edges,
          potential_cycles: potentialCycles,
          orphan_sheets: orphanSheets,
          formula_totals: formulaTotals,
        };
      });
    },

    async "excel.compare_ranges"(args = {}) {
      if (!args.address_a) throw new HostError(CODES.INVALID, "address_a is required");
      const tol = Number.isFinite(Number(args.tolerance)) ? Math.abs(Number(args.tolerance)) : 1e-9;
      return run(async (ctx) => {
        const wsA = sheetOf(ctx, args.sheet_a);
        const wsB = sheetOf(ctx, args.sheet_b ?? args.sheet_a);
        wsA.load("name");
        wsB.load("name");
        const rA = wsA.getRange(args.address_a);
        const rB = wsB.getRange(args.address_b ?? args.address_a);
        rA.load(["address", "rowIndex", "columnIndex", "rowCount", "columnCount", "values", "formulas"]);
        rB.load(["address", "rowIndex", "columnIndex", "rowCount", "columnCount", "values", "formulas"]);
        await ctx.sync();
        const rows = Math.min(rA.rowCount, rB.rowCount, 500);
        const cols = Math.min(rA.columnCount, rB.columnCount, 50);
        const diffs = [];
        let changed = 0;
        let totalVariance = 0;
        let maxAbsDelta = 0;

        for (let r = 0; r < rows; r += 1) {
          for (let c = 0; c < cols; c += 1) {
            const va = rA.values[r]?.[c];
            const vb = rB.values[r]?.[c];
            const fa = rA.formulas[r]?.[c];
            const fb = rB.formulas[r]?.[c];
            const bothNum = typeof va === "number" && typeof vb === "number";
            const valueDiff = bothNum ? Math.abs(vb - va) > tol : va !== vb;
            const formulaChanged = String(fa ?? "") !== String(fb ?? "") && (String(fa ?? "").startsWith("=") || String(fb ?? "").startsWith("="));
            if (!valueDiff && !formulaChanged) continue;
            changed += 1;
            const delta = bothNum ? Math.round((vb - va) * 1e6) / 1e6 : null;
            if (delta !== null) {
              totalVariance += delta;
              if (Math.abs(delta) > maxAbsDelta) maxAbsDelta = Math.abs(delta);
            }
            if (diffs.length < 50) {
              diffs.push({
                cell_a: formatCell({ row: rA.rowIndex + r + 1, col: rA.columnIndex + c + 1 }),
                cell_b: formatCell({ row: rB.rowIndex + r + 1, col: rB.columnIndex + c + 1 }),
                a: va,
                b: vb,
                ...(delta !== null ? { delta, pct_delta: va !== 0 ? Math.round(((vb - va) / Math.abs(va)) * 10000) / 100 : null } : {}),
                ...(formulaChanged ? { formula_a: fa, formula_b: fb } : {}),
              });
            }
          }
        }
        return {
          range_a: `${wsA.name}!${bareAddress(rA.address)}`,
          range_b: `${wsB.name}!${bareAddress(rB.address)}`,
          shape_mismatch: rA.rowCount !== rB.rowCount || rA.columnCount !== rB.columnCount,
          cells_compared: rows * cols,
          identical: changed === 0 && rA.rowCount === rB.rowCount && rA.columnCount === rB.columnCount,
          changed_count: changed,
          total_numeric_variance: Math.round(totalVariance * 1e6) / 1e6,
          max_abs_delta: Math.round(maxAbsDelta * 1e6) / 1e6,
          diffs,
        };
      });
    },

    async "excel.clean_range"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "address is required");
      guardAddress(args.address);
      const ref = resolveRef(args.sheet, args.address);
      const doTrim = asBoolean(args.trim, "trim") ?? true;
      const doCoerce = asBoolean(args.coerce_numbers, "coerce_numbers") ?? true;
      const textCase = String(args.text_case ?? "none").toLowerCase();
      if (!["none", "title", "upper", "lower"].includes(textCase)) {
        throw new HostError(CODES.INVALID, `text_case must be none, title, upper, or lower; got ${JSON.stringify(args.text_case)}`);
      }
      const toTitle = (s) => s.replace(/\w\S*/g, (w) => w[0].toUpperCase() + w.slice(1).toLowerCase());
      const tryNumber = (s) => {
        const trimmed = s.trim();
        if (!trimmed) return null;
        // Accounting negatives in parentheses: "($1,250.50)", "(500)", "(12.5%)"
        const paren = /^\(([^()]+)\)$/.exec(trimmed);
        const body = paren ? paren[1].trim() : trimmed;
        const pct = body.endsWith("%");
        const raw = (pct ? body.slice(0, -1) : body).trim();
        // Leading sign before or after optional currency symbol: "-$1,250.50", "$-1,250.50"
        const negMatch = /^-\s*([£$€¥]\s*)?(.+)$/.exec(raw) || /^([£$€¥]\s*)-\s*(.+)$/.exec(raw);
        const negative = Boolean(paren || negMatch);
        const stripped = (negMatch ? negMatch[2] : raw.replace(/^[£$€¥]\s*/, "")).replace(/,/g, "").trim();
        // Preserve leading-zero codes (ZIP "02138", ID "0042") as text unless formatted with currency/percent/sign.
        const plainInteger = !paren && !pct && !negMatch && !/^[£$€¥]/.test(raw);
        if (plainInteger && /^0\d+$/.test(stripped)) return null;
        if (!/^\d+(?:\.\d+)?$/.test(stripped)) return null;
        const n = Number(stripped) * (negative ? -1 : 1);
        if (!Number.isFinite(n)) return null;
        return pct ? n / 100 : n;
      };
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        ws.load("name");
        const range = ws.getRange(ref.address);
        range.load(["address", "values", "formulas"]);
        await ctx.sync();
        let cleaned = 0;
        let coerced = 0;
        let formulasKept = 0;
        const next = range.formulas.map((row, r) =>
          row.map((f, c) => {
            if (typeof f === "string" && f.startsWith("=")) {
              formulasKept += 1;
              return f;
            }
            const raw = range.values[r]?.[c];
            if (typeof raw !== "string") return raw;
            let val = doTrim ? raw.replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim() : raw;
            if (doCoerce) {
              const num = tryNumber(val);
              if (num !== null) {
                coerced += 1;
                cleaned += 1;
                return num;
              }
            }
            if (textCase === "upper") val = val.toUpperCase();
            else if (textCase === "lower") val = val.toLowerCase();
            else if (textCase === "title") val = toTitle(val);
            if (val !== raw) cleaned += 1;
            // Writing to range.formulas/formulas2 parses strings starting with =/+/-/@ as
            // formulas and strips leading zeros ("02138" -> 2138) unless escaped with '.
            return asLiteral(val, { forceText: /^0\d+$/.test(val) });
          }),
        );
        setFormulas(range, next);
        await ctx.sync();
        return {
          sheet: ws.name,
          address: bareAddress(range.address),
          cells_cleaned: cleaned,
          numbers_coerced: coerced,
          formulas_preserved: formulasKept,
          anchor: excelAnchor(ws.name, bareAddress(range.address)),
        };
      });
    },

    async "excel.list_filters"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("name");
        const af = ws.autoFilter;
        af?.load?.(["enabled", "isDataFiltered", "filterCriteria"]);
        const tables = ws.tables;
        tables?.load?.("items/name");
        await ctx.sync();
        let sheetFilter = null;
        if (af?.enabled) {
          let rangeAddr = null;
          try {
            const r = af.getRange();
            r.load("address");
            await ctx.sync();
            rangeAddr = bareAddress(r.address);
          } catch { /* no range */ }
          sheetFilter = {
            enabled: true,
            filtered: Boolean(af.isDataFiltered),
            address: rangeAddr,
            criteria: af.filterCriteria ?? [],
          };
        }
        const tableFilters = [];
        for (const t of tables?.items ?? []) {
          try {
            t.columns.load("items/name,items/filter/criteria");
            await ctx.sync();
            const active = t.columns.items
              .filter((col) => col.filter?.criteria)
              .map((col) => ({ column: col.name, criteria: col.filter.criteria }));
            if (active.length) tableFilters.push({ table: t.name, active });
          } catch { /* older Excel */ }
        }
        return { sheet: ws.name, sheet_filter: sheetFilter, table_filters: tableFilters };
      });
    },

    async "excel.convert_to_values"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "address is required");
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("name");
        guardAddress(args.address);
        const range = ws.getRange(args.address);
        range.load(["address", "values", "formulas"]);
        await ctx.sync();
        let formulaCount = 0;
        for (const row of range.formulas ?? []) {
          for (const f of row) if (typeof f === "string" && f.startsWith("=")) formulaCount += 1;
        }
        range.values = range.values;
        await ctx.sync();
        return {
          sheet: ws.name,
          address: bareAddress(range.address),
          formulas_frozen: formulaCount,
          anchor: excelAnchor(ws.name, bareAddress(range.address)),
        };
      });
    },

    async "excel.set_sheet_visibility"(args = {}) {
      const VIS = new Set(["Visible", "Hidden", "VeryHidden"]);
      if (!args.sheet) throw new HostError(CODES.INVALID, "sheet is required");
      if (!VIS.has(args.visibility)) {
        throw new HostError(CODES.INVALID, `visibility must be Visible, Hidden, or VeryHidden; got ${JSON.stringify(args.visibility)}`);
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load(["name", "visibility"]);
        await ctx.sync();
        const before = ws.visibility;
        ws.visibility = args.visibility;
        await ctx.sync();
        return { sheet: ws.name, before, visibility: args.visibility };
      });
    },

    async "excel.configure_chart_series"(args = {}) {
      const TRENDLINES = new Set(["Linear", "Exponential", "Polynomial", "MovingAverage"]);
      const color = args.color ? normaliseColour(args.color, "color") : null;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("name");
        const charts = ws.charts;
        charts.load("items/name");
        await ctx.sync();
        const chart =
          typeof args.chart === "number"
            ? charts.items[args.chart]
            : charts.items.find((c) => c.name === String(args.chart)) ?? charts.items[Number(args.chart)];
        if (!chart) throw new HostError(CODES.INVALID, `no chart “${args.chart}” on ${ws.name}`);
        chart.series.load("items/name");
        await ctx.sync();
        const idx = Number.isInteger(args.series_index) ? args.series_index : 0;
        const series = chart.series.items[idx];
        if (!series) throw new HostError(CODES.BOUNDS, `chart “${chart.name}” has no series at index ${idx}`);
        if (color) {
          series.format?.fill?.setSolidColor?.(color);
          if (series.format?.line) series.format.line.color = color;
        }
        const showDataLabels = asBoolean(args.show_data_labels, "show_data_labels");
        const hasLabelConfig =
          typeof args.show_percentage === "boolean" ||
          typeof args.show_category === "boolean" ||
          Boolean(args.number_format);
        if (showDataLabels !== undefined) series.hasDataLabels = showDataLabels;
        else if (hasLabelConfig) series.hasDataLabels = true;
        if (series.dataLabels && showDataLabels !== false) {
          if (typeof args.show_percentage === "boolean") series.dataLabels.showPercentage = args.show_percentage;
          if (typeof args.show_category === "boolean") series.dataLabels.showCategoryName = args.show_category;
          if (args.number_format) series.dataLabels.numberFormat = String(args.number_format);
        }
        if (args.axis_group === "Primary" || args.axis_group === "Secondary") {
          series.axisGroup = args.axis_group;
        }
        if (args.trendline) {
          if (args.trendline === "none" && series.trendlines?.load) {
            series.trendlines.load("items");
            await ctx.sync();
            for (const tl of series.trendlines.items ?? []) tl.delete?.();
          } else if (TRENDLINES.has(args.trendline)) {
            series.trendlines?.add?.(args.trendline);
          } else {
            throw new HostError(CODES.INVALID, `unknown trendline “${args.trendline}”`);
          }
        }
        await ctx.sync();
        return { sheet: ws.name, chart: chart.name, series_index: idx, series_name: series.name };
      });
    },
  };
}
