// What a change will overwrite, read just before it is made, so it can be undone.
//
// Loaded the first time a change is about to be made: a pane that is only being read
// from never needs it (docs/01 §7.3 — the budget is what it takes to open the pane).

import { parseRange, formatRange, formatCell } from "../../core/a1.js";
import { asBoolean } from "../../core/verbs.js";
import { resolveRef as defaultResolveRef, formulaProp as defaultFormulaProp, readFormulas as defaultReadFormulas, restoreCell as defaultRestoreCell, LIMITS as DEFAULT_LIMITS } from "./index.js";

const MAX_EXCEL_ROW = 1048576;
const MAX_EXCEL_COL = 16384;

/** Convert an Office.js freezePanes.getLocationOrNullObject() range ("1:1", "A1:XFD2", "A:A", "A1:B1048576", "A1:B2") to the cell where freeze_panes should re-freeze. */
function frozenRangeToCell(addr) {
  const parsed = parseRange(addr);
  if (parsed.entireRow || (parsed.start.row === 1 && parsed.start.col === 1 && parsed.end.col >= MAX_EXCEL_COL && parsed.end.row < MAX_EXCEL_ROW)) {
    return formatCell({ row: parsed.end.row + 1, col: 1 });
  }
  if (parsed.entireColumn || (parsed.start.row === 1 && parsed.start.col === 1 && parsed.end.row >= MAX_EXCEL_ROW && parsed.end.col < MAX_EXCEL_COL)) {
    return formatCell({ row: 1, col: parsed.end.col + 1 });
  }
  if (parsed.start.row === 1 && parsed.start.col === 1 && parsed.end.row < MAX_EXCEL_ROW && parsed.end.col < MAX_EXCEL_COL) {
    return formatCell({ row: parsed.end.row + 1, col: parsed.end.col + 1 });
  }
  return addr;
}

const NAMED_RANGE_REF =
  /^=?(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?|\$?[A-Z]+:\$?[A-Z]+|\$?\d+:\$?\d+)$/i;

const FORMAT_FIELDS = [
  ["bold", "bold"],
  ["italic", "italic"],
  ["font_size", "fontSize"],
  ["number_format", "numberFormat"],
  ["fill", "fill"],
  ["font_color", "fontColor"],
  ["wrap_text", "wrapText"],
  ["horizontal_alignment", "horizontalAlignment"],
];

/** @param {object} h  the adapter's helpers, as extra.js takes them, plus CREATED */
export function inverseFor(h) {
  const {
    run,
    sheetOf,
    tableOf,
    pivotOf,
    describePivot,
    bareAddress,
    usedRangeOf,
    describeTarget,
    resolveRef = defaultResolveRef,
    formulaProp = defaultFormulaProp,
    readFormulas = defaultReadFormulas,
    restoreCell = defaultRestoreCell,
    LIMITS = DEFAULT_LIMITS,
    impl,
    toMatrix,
    widthOf,
    CREATED,
    AGGREGATIONS,
  } = h;

  const resolveSheet = async (sheet) => {
    if (sheet) return sheet;
    return run(async (ctx) => {
      const ws = sheetOf(ctx);
      await ctx.sync();
      return ws.name;
    });
  };

  const encodeMatrix = (values, formulas) => {
    const src = formulas ?? values;
    return src.map((row, r) => row.map((f, c) => restoreCell(values?.[r]?.[c], f)));
  };

  /** Before-state for the inverse operation; null when there is none to capture. */
  return async function captureInverse(change) {
    const { verb, args } = change;
    if (verb === "excel.append_rows" && args.table) {
      if (!Array.isArray(args.values) || !args.values.length) return null;
      const matrix = toMatrix(args.values);
      const info = await run(async (ctx) => {
        const { table, rows } = await tableOf(ctx, args);
        table.load(["name", "worksheet/name"]);
        await ctx.sync();
        return { sheet: table.worksheet?.name ?? args.sheet, table: table.name, rows };
      });
      return {
        verb: "excel.delete_table_row",
        args: {
          sheet: info.sheet,
          table: info.table,
          index: info.rows,
          ...(matrix.length > 1 ? { count: matrix.length } : {}),
        },
      };
    }
    if (verb === "excel.write_range" || verb === "excel.write_formulas" || verb === "excel.append_rows") {
      const raw = args.values ?? args.formulas;
      const matrix = toMatrix(raw);
      let anchor = args.address;
      if (verb === "excel.append_rows") {
        const used = await usedRangeOf(args.sheet);
        const parsed = used ? parseRange(used) : null;
        anchor = formatCell({ row: parsed ? parsed.end.row + 1 : 1, col: parsed ? parsed.start.col : 1 });
      }
      const where = await describeTarget(args.sheet, anchor, matrix);
      const before = await run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(where.sheet);
        const range = ws.getRange(where.address);
        const fProp = formulaProp(range);
        range.load(["address", "values", fProp]);
        await ctx.sync();
        return { address: bareAddress(range.address), formulas: encodeMatrix(range.values, readFormulas(range)) };
      });
      return { verb: "excel.write_formulas", args: { sheet: where.sheet, address: before.address, formulas: before.formulas } };
    }
    if (verb === "excel.format_range") {
      const ref = resolveRef(args.sheet, args.address);
      const before = await impl["excel.read_format"]({ sheet: ref.sheet, address: ref.address });
      const f = before.format;
      const requested = FORMAT_FIELDS.filter(([argKey]) => args[argKey] !== undefined);
      const fields = requested.length ? requested : FORMAT_FIELDS;
      const back = { sheet: before.sheet, address: ref.address };
      for (const [argKey, fmtKey] of fields) {
        const val = f[fmtKey];
        if (val === null) return null; // mixed format across range cannot be restored losslessly
        if (val === undefined) continue;
        back[argKey] = argKey === "fill" && val === "" ? "none" : val;
      }
      return { verb: "excel.format_range", args: back };
    }
    if (verb === "excel.add_sheet") {
      return { verb: "excel.delete_sheet", args: { sheet: args.name ? String(args.name).trim() : null } };
    }
    if (verb === "excel.duplicate_sheet") {
      return { verb: "excel.delete_sheet", args: { sheet: args.new_name ? String(args.new_name).trim() : null } };
    }
    if (verb === "excel.rename_sheet") {
      const from = await resolveSheet(args.sheet);
      return { verb: "excel.rename_sheet", args: { sheet: String(args.new_name).trim(), new_name: from } };
    }
    // Excel names what it creates, so these are finished from the result
    // (completeInverse). Before the fix the undo named whichever chart or table was
    // last *before* the new one — and deleted that.
    if (CREATED[verb]) return { verb: CREATED[verb].undo, args: { sheet: args.sheet, [CREATED[verb].key]: null } };
    if (verb === "excel.create_pivot") {
      const dstRef = resolveRef(args.dest_sheet, args.dest);
      return { verb: "excel.delete_pivot", args: { sheet: dstRef.sheet ?? args.dest_sheet, pivot: args.name } };
    }
    if (verb === "excel.add_table_row") {
      const rows = await run(async (ctx) => (await tableOf(ctx, args)).rows);
      return { verb: "excel.delete_table_row", args: { sheet: args.sheet, table: args.table, index: Number.isInteger(args.index) && args.index >= 0 && args.index < rows ? args.index : rows } };
    }
    if (verb === "excel.delete_table_row") {
      const values = await run(async (ctx) => {
        const { table, rows } = await tableOf(ctx, args);
        if (!(args.index >= 0 && args.index < rows)) return null;
        const row = table.rows.getItemAt(args.index);
        if (typeof row.getRange === "function") {
          const r = row.getRange();
          const fProp = formulaProp(r);
          r.load(["values", fProp]);
          await ctx.sync();
          const encoded = encodeMatrix(r.values, readFormulas(r));
          return encoded[0];
        }
        row.load("values");
        await ctx.sync();
        return row.values?.[0] ?? null;
      });
      return values ? { verb: "excel.add_table_row", args: { sheet: args.sheet, table: args.table, index: args.index, values } } : null;
    }
    if (verb === "excel.move_sheet") {
      const before = await run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(args.sheet);
        ws.load("position");
        await ctx.sync();
        return ws.position;
      });
      return { verb: "excel.move_sheet", args: { sheet: args.sheet, position: before } };
    }
    if (verb === "excel.update_pivot") {
      // The whole layout as it is now, not only the areas named: a field that moves
      // comes off another axis. (A refresh cannot be un-read; the layout still can be.)
      const before = await run(async (ctx) => describePivot(ctx, await pivotOf(ctx, args)));
      return {
        verb: "excel.update_pivot",
        args: {
          sheet: before.sheet,
          pivot: before.name,
          rows: before.rows,
          columns: before.columns,
          filters: before.filters,
          values: before.values.map((v) => ({ field: v.field, ...(AGGREGATIONS[v.summarize_by] ? { summarize_by: v.summarize_by } : {}) })),
        },
      };
    }
    if (verb === "excel.add_comment") {
      const ref = resolveRef(args.sheet, args.cell);
      return { verb: "excel.delete_comment", args: { sheet: await resolveSheet(ref.sheet), cell: ref.address } };
    }
    if (verb === "excel.set_named_range") {
      // A name that already existed is being pointed somewhere else: the undo points it
      // back. Deleting it — what this used to do — lost a name the user had defined.
      const name = String(args.name ?? "").trim();
      let was = await run(async (ctx) => {
        if (!ctx?.workbook?.names?.getItemOrNullObject || !name) return undefined;
        const item = ctx.workbook.names.getItemOrNullObject(name);
        item.load(["isNullObject", "name", "formula"]);
        await ctx.sync();
        return item.isNullObject ? null : { name: item.name, refers_to: item.formula };
      });
      if (was === undefined) {
        const names = await impl["excel.list_named_ranges"]();
        was = names.names.find((n) => String(n.name).toLowerCase() === name.toLowerCase()) ?? null;
      }
      if (!was) return { verb: "excel.delete_named_range", args: { name } };
      const ref = NAMED_RANGE_REF.exec(String(was.refers_to ?? ""));
      // A name defined by a formula rather than a range cannot be put back with this verb.
      return ref ? { verb: "excel.set_named_range", args: { name: was.name, sheet: (ref[1] ?? ref[2]).replace(/''/g, "'"), address: ref[3].replace(/\$/g, "") } } : null;
    }
    if (verb === "excel.fill_down") {
      const ref = resolveRef(args.sheet, args.address);
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        const fProp = formulaProp(range);
        range.load(["address", "values", fProp]);
        await ctx.sync();
        return { sheet: ws.name, address: bareAddress(range.address), formulas: encodeMatrix(range.values, readFormulas(range)) };
      });
      return { verb: "excel.write_formulas", args: { sheet: before.sheet, address: before.address, formulas: before.formulas } };
    }
    if (verb === "excel.append_columns") {
      const is1D = Array.isArray(args.values) && args.values.length > 0 && !args.values.some(Array.isArray);
      const norm = is1D ? args.values.map((v) => [v]) : Array.isArray(args.values) ? args.values : [[args.values]];
      const rows = norm.length;
      const width = Math.max(1, widthOf(norm), Array.isArray(args.headers) ? args.headers.length : 0);
      const height = Array.isArray(args.headers) && args.headers.length ? rows + 1 : rows;
      const used = await usedRangeOf(args.sheet);
      const sheetName = await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("name");
        await ctx.sync();
        return ws.name;
      });
      const parsed = used ? parseRange(used) : null;
      const startRow = parsed ? parsed.start.row : 1;
      const startCol = parsed ? parsed.end.col + 1 : 1;
      const address = formatRange({
        start: { row: startRow, col: startCol },
        end: { row: startRow + height - 1, col: startCol + width - 1 },
      });
      return { verb: "excel.clear_range", args: { sheet: sheetName, address, clear_type: "contents" } };
    }
    if (verb === "excel.copy_range") {
      // The destination is either a corner (sized to source) or a multi-cell tile (exact
      // multiple of source): restore every overwritten cell as formulas/literal text.
      const srcRef = resolveRef(args.sheet, args.source);
      const dstRef = resolveRef(args.dest_sheet ?? srcRef.sheet, args.dest);
      const src = parseRange(srcRef.address);
      const dst = parseRange(dstRef.address);
      const srcRows = src.end.row - src.start.row + 1;
      const srcCols = src.end.col - src.start.col + 1;
      const dstRows = dst.end.row - dst.start.row + 1;
      const dstCols = dst.end.col - dst.start.col + 1;
      const tiled = (dstRows > 1 || dstCols > 1) && dstRows % srcRows === 0 && dstCols % srcCols === 0;
      const rows = tiled ? dstRows : srcRows;
      const cols = tiled ? dstCols : srcCols;
      if (rows * cols > LIMITS.writeCells) return null;
      const address = formatRange({ start: dst.start, end: { row: dst.start.row + rows - 1, col: dst.start.col + cols - 1 } });
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, dstRef.sheet);
        const range = ws.getRange(address);
        const fProp = formulaProp(range);
        range.load(["values", fProp]);
        await ctx.sync();
        return { sheet: ws.name, formulas: encodeMatrix(range.values, readFormulas(range)) };
      });
      return { verb: "excel.write_formulas", args: { sheet: before.sheet, address, formulas: before.formulas } };
    }
    if (verb === "excel.resize") {
      const ref = resolveRef(args.sheet, args.address);
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        const fmt = range.format;
        fmt.load(["columnWidth", "rowHeight"]);
        if (typeof range.load === "function") range.load(["rowCount", "columnCount"]);
        await ctx.sync();
        let column_widths = null;
        let row_heights = null;
        if (args.column_width && fmt.columnWidth === null && typeof range.getColumn === "function" && range.columnCount > 0 && range.columnCount <= 100) {
          const cols = Array.from({ length: range.columnCount }, (_, c) => {
            const col = range.getColumn(c);
            col.format.load("columnWidth");
            return col;
          });
          await ctx.sync();
          const list = cols.map((col) => col.format.columnWidth);
          if (list.every((w) => typeof w === "number" && w > 0)) column_widths = list;
        }
        if (args.row_height && fmt.rowHeight === null && typeof range.getRow === "function" && range.rowCount > 0 && range.rowCount <= 200) {
          const rows = Array.from({ length: range.rowCount }, (_, r) => {
            const row = range.getRow(r);
            row.format.load("rowHeight");
            return row;
          });
          await ctx.sync();
          const list = rows.map((row) => row.format.rowHeight);
          if (list.every((ht) => typeof ht === "number" && ht > 0)) row_heights = list;
        }
        return { sheet: ws.name, column_width: fmt.columnWidth, row_height: fmt.rowHeight, column_widths, row_heights };
      });
      const back = { sheet: before.sheet, address: ref.address };
      if (args.column_width) {
        if (before.column_width) back.column_width = before.column_width;
        else if (before.column_widths) back.column_widths = before.column_widths;
      }
      if (args.row_height) {
        if (before.row_height) back.row_height = before.row_height;
        else if (before.row_heights) back.row_heights = before.row_heights;
      }
      return back.column_width || back.row_height || back.column_widths || back.row_heights ? { verb: "excel.resize", args: back } : null;
    }
    if (verb === "excel.insert_columns") {
      const ref = resolveRef(args.sheet, args.address);
      return { verb: "excel.delete_columns", args: { sheet: await resolveSheet(ref.sheet), address: ref.address, count: args.count } };
    }
    if (verb === "excel.filter") {
      if (asBoolean(args.clear, "clear") === true) return null;
      const ref = resolveRef(args.sheet, args.address);
      const sheet = await resolveSheet(ref.sheet);
      const scope = await run(async (ctx) => {
        const ws = sheetOf(ctx, sheet);
        if (typeof ws?.getRange !== "function" || !ref.address) return null;
        if (ws.tables?.load) {
          ws.tables.load("items/name");
          await ctx.sync();
          const target = parseRange(bareAddress(ref.address));
          const entries = ws.tables.items.map((t) => {
            const r = t.getRange();
            r.load("address");
            return { table: t, range: r };
          });
          if (entries.length) {
            await ctx.sync();
            for (const entry of entries) {
              const b = parseRange(bareAddress(entry.range.address));
              if (target.start.row <= b.end.row && b.start.row <= target.end.row && target.start.col <= b.end.col && b.start.col <= target.end.col) {
                return { table: entry.table.name };
              }
            }
          }
        }
        return { scope: "sheet" };
      });
      return { verb: "excel.filter", args: { sheet, ...(scope ?? {}), clear: true } };
    }
    if (verb === "excel.insert_rows") {
      const ref = resolveRef(args.sheet, args.address);
      return { verb: "excel.delete_rows", args: { sheet: await resolveSheet(ref.sheet), address: ref.address, ...(args.count !== undefined ? { count: args.count } : {}) } };
    }
    if (verb === "excel.set_number_format") {
      const ref = resolveRef(args.sheet, args.address);
      const before = await impl["excel.read_format"]({ sheet: ref.sheet, address: ref.address });
      const nf = before.format.numberFormat;
      if (nf === null || nf === undefined || (typeof nf === "string" && !nf.trim())) return null;
      return { verb: "excel.set_number_format", args: { sheet: before.sheet, address: ref.address, format: nf } };
    }
    if (verb === "excel.set_tab_color") {
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load(["name", "tabColor"]);
        await ctx.sync();
        return { sheet: ws.name, color: ws.tabColor ?? "" };
      });
      return { verb: "excel.set_tab_color", args: before };
    }
    if (verb === "excel.toggle_table_totals") {
      const before = await run(async (ctx) => {
        const { table } = await tableOf(ctx, args);
        table.load(["name", "showTotals", "worksheet/name"]);
        await ctx.sync();
        const show = Boolean(table.showTotals);
        let totals = null;
        if (show && typeof table.getTotalRowRange === "function" && table.columns?.load) {
          table.columns.load("items/name");
          const tr = table.getTotalRowRange();
          const fProp = formulaProp(tr);
          tr.load(["values", fProp]);
          await ctx.sync();
          const names = table.columns.items.map((c) => c.name);
          const fRow = readFormulas(tr)[0];
          const vRow = tr.values[0];
          totals = {};
          for (let i = 0; i < names.length; i++) {
            const v = vRow[i];
            const f = fRow[i];
            if (typeof f === "string" && f.startsWith("=") && f !== v) totals[names[i]] = f;
            else totals[names[i]] = v === null || v === undefined ? "" : String(v);
          }
          if (!Object.keys(totals).length) totals = null;
        }
        return { sheet: table.worksheet?.name ?? args.sheet, table: table.name, show, ...(totals ? { totals } : {}) };
      });
      return { verb: "excel.toggle_table_totals", args: before };
    }
    if (verb === "excel.hide_rows" || verb === "excel.hide_columns") {
      const ref = resolveRef(args.sheet, args.address);
      const addr = ref.address ? formatRange(parseRange(ref.address)) : ref.address;
      const sheet = await resolveSheet(ref.sheet);
      const prop = verb === "excel.hide_rows" ? "rowHidden" : "columnHidden";
      const prior = await run(async (ctx) => {
        const ws = sheetOf(ctx, sheet);
        if (typeof ws?.getRange !== "function" || !addr) return undefined;
        const range = ws.getRange(addr);
        range.load(prop);
        await ctx.sync();
        return range[prop];
      });
      if (prior === null) return null; // mixed hidden/visible rows or columns
      const target = asBoolean(args.hidden, "hidden") ?? true;
      const hidden = typeof prior === "boolean" ? prior : !target;
      return { verb, args: { ...args, sheet, address: addr, hidden } };
    }
    if (verb === "excel.merge_cells") {
      const ref = resolveRef(args.sheet, args.address);
      const sheet = await resolveSheet(ref.sheet);
      const losesData = await run(async (ctx) => {
        const ws = sheetOf(ctx, sheet);
        if (typeof ws?.getRange !== "function" || !ref.address) return false;
        const range = ws.getRange(ref.address);
        const fProp = formulaProp(range);
        range.load(["values", fProp]);
        await ctx.sync();
        const vals = range.values;
        const fmls = readFormulas(range);
        for (let r = 0; r < vals.length; r++) {
          for (let c = 0; c < vals[r].length; c++) {
            if (r === 0 && c === 0) continue;
            const v = vals[r][c];
            const f = fmls?.[r]?.[c];
            if (v !== "" && v !== null && v !== undefined) return true;
            if (typeof f === "string" && f.startsWith("=")) return true;
          }
        }
        return false;
      });
      return losesData ? null : { verb: "excel.unmerge_cells", args: { sheet, address: ref.address } };
    }
    if (verb === "excel.freeze_panes") {
      const ref = resolveRef(args.sheet, args.address);
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        ws.load("name");
        const loc = ws.freezePanes?.getLocationOrNullObject?.();
        if (loc) loc.load(["isNullObject", "address"]);
        await ctx.sync();
        return {
          sheet: ws.name,
          address: loc && !loc.isNullObject ? frozenRangeToCell(bareAddress(loc.address)) : null,
        };
      }).catch(() => (ref.sheet ? { sheet: ref.sheet, address: null } : null));
      if (!before) return null;
      return before.address
        ? { verb: "excel.freeze_panes", args: { sheet: before.sheet, address: before.address, freeze: true } }
        : { verb: "excel.freeze_panes", args: { sheet: before.sheet, freeze: false } };
    }
    if (verb === "excel.protect_sheet") {
      const sheet = await resolveSheet(args.sheet);
      const prior = await run(async (ctx) => {
        const ws = sheetOf(ctx, sheet);
        if (!ws?.protection?.load) return undefined;
        ws.protection.load("protected");
        await ctx.sync();
        return ws.protection.protected;
      });
      const target = asBoolean(args.protect, "protect") ?? true;
      const protect = typeof prior === "boolean" ? prior : !target;
      return { verb: "excel.protect_sheet", args: { sheet, protect } };
    }
    if (verb === "excel.clean_range" || verb === "excel.convert_to_values") {
      const ref = resolveRef(args.sheet, args.address);
      const direct = await run(async (ctx) => {
        if (!ctx?.workbook?.worksheets) return undefined;
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.load(["address", "rowCount", "columnCount"]);
        await ctx.sync();
        if (range.rowCount * range.columnCount > LIMITS.writeCells) return null;
        const fProp = formulaProp(range);
        range.load(["values", fProp]);
        await ctx.sync();
        return {
          sheet: ws.name,
          address: bareAddress(range.address),
          formulas: encodeMatrix(range.values, readFormulas(range)),
        };
      });
      if (direct === null) return null;
      if (direct) return { verb: "excel.write_formulas", args: direct };
      const before = await impl["excel.read_range"]({ sheet: ref.sheet, address: ref.address, include_formulas: true });
      if (before.truncated) return null;
      return { verb: "excel.write_formulas", args: { sheet: before.sheet, address: before.address, formulas: before.formulas } };
    }
    if (verb === "excel.set_sheet_visibility") {
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load(["name", "visibility"]);
        await ctx.sync();
        return { sheet: ws.name, visibility: ws.visibility };
      });
      return { verb: "excel.set_sheet_visibility", args: before };
    }
    if (verb === "excel.goal_seek") {
      const setRef = resolveRef(args.sheet, args.set_cell);
      const changeRef = resolveRef(args.sheet ?? setRef.sheet, args.by_changing);
      const current = await impl["excel.read_range"]({ sheet: changeRef.sheet, address: changeRef.address });
      return { verb: "excel.write_range", args: { sheet: current.sheet, address: current.address, values: current.values } };
    }
    return null;
  };
}
