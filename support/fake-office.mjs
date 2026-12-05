// The Office host APIs, as a test double: Excel.run, Word.run and the common
// document/CoercionType surface, with every call recorded.
//
// These are shape-faithful rather than clever. A range knows its address and size, takes
// `load("…")` and ignores it, and a `formulas` assignment is read back from `values`, which
// is what the real object does once it has synced. What the tests assert is what
// src/ui/office-host.js asked for and what it handed back — addresses, sizes, colours,
// number formats, table names, the mode passed to clear() — because that is the part the
// pane decides and the part a person would notice going into their workbook.

class Range {
  constructor({ address, rowCount, columnCount, values = null, worksheet = null, workbook = null }) {
    this.address = address;
    this.rowCount = rowCount;
    this.columnCount = columnCount;
    this.values = values ?? Array.from({ length: rowCount }, () => Array.from({ length: columnCount }, () => ""));
    this.worksheet = worksheet;
    this.workbook = workbook;
    this.loaded = [];
    this.cleared = null;
    this.numberFormat = null;
    this.format = formatObject();
  }

  load(fields) {
    this.loaded.push(fields);
    return this;
  }

  get formulas() {
    return this.values;
  }

  /** Excel evaluates what was written; for the test the cell reads back what was assigned. */
  set formulas(matrix) {
    this.values = matrix;
    this.rowCount = matrix.length;
    this.columnCount = matrix[0]?.length ?? 0;
  }

  getCell(row, column) {
    return new Range({
      address: cellAddress(this.address, row, column),
      rowCount: 1,
      columnCount: 1,
      values: [[this.values[row]?.[column] ?? ""]],
      worksheet: this.worksheet,
      workbook: this.workbook,
    });
  }

  getResizedRange(rowDelta, columnDelta) {
    const rowCount = Math.max(1, rowDelta + 1);
    const columnCount = Math.max(1, columnDelta + 1);
    const values = Array.from({ length: rowCount }, (_, r) => Array.from({ length: columnCount }, (_, c) => this.values[r]?.[c] ?? ""));
    return new Range({ address: this.address, rowCount, columnCount, values, worksheet: this.worksheet, workbook: this.workbook });
  }

  clear(mode) {
    this.cleared = mode;
    this.values = this.values.map((row) => row.map(() => ""));
  }
}

function cellAddress(address, row, column) {
  return `${address.split("!")[0]}!R${row + 1}C${column + 1}`;
}

function formatObject() {
  const borders = new Map();
  return {
    font: {},
    fill: {},
    horizontalAlignment: null,
    verticalAlignment: null,
    wrapText: null,
    autofitColumnsCalls: 0,
    autofitRowsCalls: 0,
    autofitColumns() {
      this.autofitColumnsCalls += 1;
    },
    autofitRows() {
      this.autofitRowsCalls += 1;
    },
    borders: {
      getItem(edge) {
        const border = { edge, style: null, weight: null };
        borders.set(edge, border);
        return border;
      },
      applied: borders,
    },
  };
}

class Worksheet {
  constructor({ name, workbook, position = 0, visibility = "Visible", used = null }) {
    this.name = name;
    this.workbook = workbook;
    this.position = position;
    this.visibility = visibility;
    this.used = used;
    this.loaded = [];
    this.activated = 0;
    this.deleted = 0;
    this.ranges = new Map();
    this.tableList = [];
    this.tables = {
      items: this.tableList,
      load: () => this,
      add: (range, hasHeaders) => {
        const table = { name: `Table${this.tableList.length + 1}`, range, hasHeaders, style: null, loaded: [], load(fields) { this.loaded.push(fields); }, getRange: () => range };
        this.tableList.push(table);
        return table;
      },
      getItem: (name) => this.tableList.find((table) => table.name === name),
    };
  }

  load(fields) {
    this.loaded.push(fields);
    return this;
  }

  activate() {
    this.activated += 1;
    this.workbook.active = this;
  }

  delete() {
    this.deleted += 1;
    this.workbook.sheets = this.workbook.sheets.filter((sheet) => sheet !== this);
    this.workbook.worksheets.items = this.workbook.sheets;
  }

  getRange(address) {
    const range = new Range({ address: `${this.name}!${address}`, rowCount: 3, columnCount: 2, worksheet: this, workbook: this.workbook });
    this.ranges.set(address, range);
    return range;
  }

  getUsedRangeOrNullObject() {
    if (!this.used) {
      const empty = new Range({ address: `${this.name}!A1`, rowCount: 0, columnCount: 0, worksheet: this, workbook: this.workbook });
      empty.isNullObject = true;
      return empty;
    }
    return new Range({ address: `${this.name}!${this.used.address}`, rowCount: this.used.rowCount, columnCount: this.used.columnCount, values: this.used.values, worksheet: this, workbook: this.workbook });
  }
}

/**
 * An Excel host: `Excel.run` hands the callback a context with one workbook in it.
 *
 * @param {object} [o]
 * @param {string[]} [o.sheets]      sheet names, in order
 * @param {string} [o.active]        the active sheet's name
 * @param {object} [o.selection]     the selected range: { address, rowCount, columnCount, values }
 * @param {object} [o.used]          the active sheet's used range, or null for an empty sheet
 */
export function createExcelHost({ sheets = ["Sheet1"], active = sheets[0], selection = { address: "A1:B2", rowCount: 2, columnCount: 2, values: [["a", "b"], ["c", "d"]] }, used = null } = {}) {
  const state = { syncs: 0, context: null };
  const workbook = { sheets: [], active: null, selection: null };
  workbook.sheets = sheets.map((name, position) => new Worksheet({ name, workbook, position, used: name === active ? used : null }));
  workbook.active = workbook.sheets.find((sheet) => sheet.name === active);
  workbook.worksheets = {
    items: workbook.sheets,
    load() {
      return this;
    },
    getActiveWorksheet: () => workbook.active,
    getItem: (name) => {
      const found = workbook.sheets.find((sheet) => sheet.name === name);
      if (!found) throw new Error(`no worksheet named ${name}`);
      return found;
    },
    add: (name) => {
      const sheet = new Worksheet({ name: name ?? `Sheet${workbook.sheets.length + 1}`, workbook, position: workbook.sheets.length });
      workbook.sheets.push(sheet);
      workbook.worksheets.items = workbook.sheets;
      return sheet;
    },
  };
  workbook.getSelectedRange = () => {
    const range = new Range({ address: `${workbook.active?.name ?? "Sheet1"}!${selection.address}`, rowCount: selection.rowCount, columnCount: selection.columnCount, values: selection.values, worksheet: workbook.active, workbook });
    workbook.selection = range;
    return range;
  };

  const Excel = {
    async run(callback) {
      const context = {
        workbook,
        sync: async () => {
          state.syncs += 1;
        },
      };
      state.context = context;
      return callback(context);
    },
  };
  return { Excel, workbook, state };
}

/** A Word host: one body, its paragraphs and tables, and a selection. */
export function createWordHost({ text = "The quick brown fox.", paragraphs = 1, tables = 0 } = {}) {
  const state = { syncs: 0, inserted: [] };
  const body = {
    text,
    loaded: [],
    load(fields) {
      this.loaded.push(fields);
      return this;
    },
    paragraphs: { items: Array.from({ length: paragraphs }, (_, index) => ({ text: `paragraph ${index + 1}` })), load() {} },
    tables: { items: Array.from({ length: tables }, () => ({ load() {} })), load() {} },
    insertTable(rows, cols, location, values) {
      state.inserted.push({ target: "body", rows, cols, location, values });
    },
  };
  const selection = {
    insertTable(rows, cols, location, values) {
      state.inserted.push({ target: "selection", rows, cols, location, values });
    },
  };
  const document = { body, getSelection: () => selection };
  const Word = {
    async run(callback) {
      return callback({ document, sync: async () => (state.syncs += 1) });
    },
  };
  return { Word, body, document, state };
}

/**
 * The common API: `Office.context.document.getSelectedDataAsync` and its write, which is
 * all PowerPoint and the older hosts offer.
 *
 * @param {object} [o]
 * @param {string} [o.text]        what is selected
 * @param {Function} [o.onRead]    replace the read entirely (to throw, to never answer)
 * @param {Function} [o.onWrite]   replace the write entirely
 */
export function createCommonDocument({ text = "selected words", host = null, onRead = null, onWrite = null } = {}) {
  const state = { reads: 0, writes: [] };
  const document = {
    getSelectedDataAsync(type, options, done) {
      state.reads += 1;
      if (onRead) return onRead(type, options, done);
      done({ status: "succeeded", value: text });
      return undefined;
    },
    setSelectedDataAsync(value, options, done) {
      state.writes.push({ value, options });
      if (onWrite) return onWrite(value, options, done);
      done({ status: "succeeded" });
      return undefined;
    },
  };
  const Office = { context: { document, ...(host ? { host } : {}) }, CoercionType: { Text: "text" } };
  return { Office, state, document };
}
