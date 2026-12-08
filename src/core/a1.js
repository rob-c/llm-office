// A1 notation, in JavaScript rather than in Excel.
//
// It is testable, and it lets a write be described — and previewed — before
// anything is touched. Every host that uses a grid addresses cells through this
// module; nothing else in the codebase parses an address.

export function columnToNumber(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function numberToColumn(n) {
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

const MAX_ROW = 1048576;
const MAX_COL = 16384;

function isValidA1Ref(ref) {
  for (const part of ref.split(":")) {
    const clean = part.replace(/\$/g, "");
    const cell = /^([A-Za-z]{1,3})(\d{1,7})$/.exec(clean);
    if (cell) {
      const col = columnToNumber(cell[1]);
      const row = Number(cell[2]);
      if (col < 1 || col > MAX_COL || row < 1 || row > MAX_ROW) return false;
    } else if (/^[A-Za-z]{1,3}$/.test(clean)) {
      const col = columnToNumber(clean);
      if (col < 1 || col > MAX_COL) return false;
    } else {
      const row = Number(clean);
      if (row < 1 || row > MAX_ROW) return false;
    }
  }
  return true;
}

/** "B2" → { row: 2, col: 2 }. Throws on nonsense or out-of-bounds coordinates. */
export function parseCell(text) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(String(text).trim());
  if (!m) throw new Error(`${text} is not a cell address like B2`);
  const row = Number(m[2]);
  const col = columnToNumber(m[1]);
  if (row < 1 || row > MAX_ROW || col < 1 || col > MAX_COL) {
    throw new Error(`${text} is outside Excel bounds (A1:XFD1048576)`);
  }
  return { row, col };
}

export function formatCell({ row, col }) {
  return `${numberToColumn(col)}${row}`;
}

/**
 * "B2", "B2:D20", "Sheet1!B2:D20", "A:A" (whole column), "1:1" (whole row).
 * Whole row/column ranges come back with `entireColumn`/`entireRow` set so the
 * caller can resolve them against the used range instead of a million cells.
 */
export function parseRange(text) {
  const raw = String(text).trim();
  const bang = raw.lastIndexOf("!");
  const local = bang === -1 ? raw : raw.slice(bang + 1);
  const rawSheet = bang === -1 ? null : raw.slice(0, bang);
  const sheet =
    rawSheet == null
      ? null
      : rawSheet.startsWith("'") && rawSheet.endsWith("'")
        ? rawSheet.slice(1, -1).replace(/''/g, "'")
        : rawSheet;
  const parts = local.split(":");
  if (parts.length > 2) throw new Error(`${text} is not a range`);

  const wholeColumn = /^\$?[A-Za-z]{1,3}$/.test(parts[0]) && (parts.length === 1 || /^\$?[A-Za-z]{1,3}$/.test(parts[1]));
  const wholeRow = /^\$?\d{1,7}$/.test(parts[0]) && (parts.length === 1 || /^\$?\d{1,7}$/.test(parts[1]));

  if (wholeColumn) {
    const a = columnToNumber(parts[0].replace(/\$/g, ""));
    const b = columnToNumber((parts[1] ?? parts[0]).replace(/\$/g, ""));
    if (a < 1 || a > MAX_COL || b < 1 || b > MAX_COL) {
      throw new Error(`${text} is outside Excel column bounds (A:XFD)`);
    }
    const out = {
      entireColumn: true,
      start: { row: 1, col: Math.min(a, b) },
      end: { row: 1, col: Math.max(a, b) },
    };
    if (sheet) out.sheet = sheet;
    return out;
  }
  if (wholeRow) {
    const a = Number(parts[0].replace(/\$/g, ""));
    const b = Number((parts[1] ?? parts[0]).replace(/\$/g, ""));
    if (a < 1 || a > MAX_ROW || b < 1 || b > MAX_ROW) {
      throw new Error(`${text} is outside Excel row bounds (1:1048576)`);
    }
    const out = {
      entireRow: true,
      start: { row: Math.min(a, b), col: 1 },
      end: { row: Math.max(a, b), col: 1 },
    };
    if (sheet) out.sheet = sheet;
    return out;
  }

  const start = parseCell(parts[0]);
  const end = parts[1] ? parseCell(parts[1]) : start;
  const out = {
    start: { row: Math.min(start.row, end.row), col: Math.min(start.col, end.col) },
    end: { row: Math.max(start.row, end.row), col: Math.max(start.col, end.col) },
  };
  if (sheet) out.sheet = sheet;
  return out;
}

export function formatRange({ start, end, entireColumn, entireRow }) {
  if (entireColumn) return `${numberToColumn(start.col)}:${numberToColumn(end.col)}`;
  if (entireRow) return `${start.row}:${end.row}`;
  const a = formatCell(start);
  const b = formatCell(end);
  return a === b ? a : `${a}:${b}`;
}

export function bounds({ start, end }) {
  return {
    r1: start.row - 1,
    c1: start.col - 1,
    r2: end.row - 1,
    c2: end.col - 1,
    rows: end.row - start.row + 1,
    cols: end.col - start.col + 1,
  };
}

export function fromBounds({ r1, c1, r2, c2 }) {
  return {
    start: { row: r1 + 1, col: c1 + 1 },
    end: { row: r2 + 1, col: c2 + 1 },
  };
}

/** The number of cells a range covers. Guards against "A:A" being 1 048 576. */
export function cellCount(range) {
  if (range.entireColumn || range.entireRow) return Infinity;
  return (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1);
}

export function addressWithSheet(sheet, address) {
  return sheet ? `${sheet}!${address}` : address;
}

/** 'Q1 Sales'!  — a sheet name as a formula writes it. */
export function quoteSheet(name) {
  return `'${String(name).replace(/'/g, "''")}'`;
}

// A reference with no sheet in front of it: A1, $B$2, A1:C9, B:B, 2:5. It must not follow
// "!" (already qualified), ":" (second half of a range), or a name character, and must not
// be followed by "(" (LOG10) or more name characters. No lookbehind: an older WebKit
// refuses the whole module for one.
const BARE_REF =
  /(^|[^A-Za-z0-9_.!$:])(\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})(?![A-Za-z0-9_(.!])/g;

/**
 * Give every sheet-less reference in a formula a sheet, so the formula means the same
 * thing wherever it is evaluated. Text in double quotes and quoted sheet names are
 * left exactly as they are.
 *
 *   qualifyFormula('=SUMIF(B2:B33,"North",F2:F33)', "Sales")
 *     → =SUMIF('Sales'!B2:B33,"North",'Sales'!F2:F33)
 */
export function qualifyFormula(formula, sheet) {
  const text = String(formula ?? "");
  if (!sheet) return text;
  const prefix = `${quoteSheet(sheet)}!`;
  return text
    .split(/("(?:[^"]|"")*"|'(?:[^']|'')*'![$A-Za-z0-9:]*|[A-Za-z_][A-Za-z0-9_.]*(?::[A-Za-z_][A-Za-z0-9_.]*)?![$A-Za-z0-9:]*|\[(?:[^\[\]]|\[[^\[\]]*\])*\])/)
    .map((part, i) => (i % 2 ? part : part.replace(BARE_REF, (m, before, ref) => (isValidA1Ref(ref) ? `${before}${prefix}${ref}` : m))))
    .join("");
}

const A1_REF = String.raw`\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7}`;
const ANY_REF = new RegExp(
  String.raw`(?:('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*(?::[A-Za-z_][A-Za-z0-9_.]*)?)!)?(${A1_REF})(?![A-Za-z0-9_(.!])`,
  "g",
);

/**
 * The cells a formula reads, in the order it names them: its direct precedents, from
 * the text alone. `sheet` is where the formula lives, for references that name none.
 *
 *   formulaReferences("=SUM(B2:B9)/Targets!$C$1", "Sales")
 *     → [{sheet:"Sales", address:"B2:B9"}, {sheet:"Targets", address:"C1"}]
 */
export function formulaReferences(formula, sheet = null) {
  // Blank out text in double quotes and bracketed structured table refs, keeping length so positions line up.
  const text = String(formula ?? "")
    .replace(/"(?:[^"]|"")*"/g, (m) => `"${" ".repeat(m.length - 2)}"`)
    .replace(/\[(?:[^\[\]]|\[[^\[\]]*\])*\]/g, (m) => `[${" ".repeat(m.length - 2)}]`);
  const out = [];
  const seen = new Set();
  for (const m of text.matchAll(ANY_REF)) {
    // A bare reference must not be the tail of a name (Rate2024) or of another reference.
    if (!m[1] && m.index > 0 && /[A-Za-z0-9_.$:!']/.test(text[m.index - 1])) continue;
    if (!isValidA1Ref(m[2])) continue;
    const on = m[1] ? m[1].replace(/^'|'$/g, "").replace(/''/g, "'") : sheet;
    const address = m[2].replace(/\$/g, "").toUpperCase();
    const key = `${on}!${address}`;
    if (seen.has(key)) continue;
    seen.add(key);
    out.push({ sheet: on, address });
  }
  return out;
}

// ────────────────────────────────────────────── a formula, or text that starts with "="?

// 10, 2.5, .5, 50%, 1e6, 1.5e-3: a number as a formula writes it — no leading sign (that is an operator)
// and no thousands separators (those make "1,200" two arguments).
const LITERAL_NUMBER = /^(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?%?$/;
const SCI_PREFIX = /^\s*(?:\d+(?:\.\d+)?|\.\d+)[eE]$/;
const CELL_REF = /^\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?#?$/;
// SUM(, AVERAGE(, IFERROR(: a call. What is inside the brackets is Excel's business —
// "B3:B10", ">1", a quoted string, an array constant — so only the shape is checked.
const FORMULA_CALL = /^[A-Za-z_][A-Za-z0-9_.]*\(/;
// 'My Sheet'!B4, 'P&L'!B4:C10, and Sales!B4#: a reference that names its sheet (with optional range or spill "#").
const SHEET_REF =
  /^(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*(?::[A-Za-z_][A-Za-z0-9_.]*)?)!\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?#?$/;
const STRING_LITERAL = /^"(?:[^"]|"")*"$/;
const BOOL_LITERAL = /^(?:TRUE|FALSE)$/i;
const NAMED_REF = /^[A-Za-z_][A-Za-z0-9_.]*$/;
// Structured table references: [@Price], [@[Unit Price]], Table1[@Rev], Table1[[#Totals],[Rev]].
const TABLE_REF = /^(?:[A-Za-z_][A-Za-z0-9_.]*\[(?:[^\[\]]|\[[^\[\]]+\])+\]|\[(?:[@#]|\[)(?:[^\[\]]|\[[^\[\]]+\])*\])$/;
const OPERATORS = "+-*/^&=<>";
const TWO_CHAR_OPS = new Set([">=", "<=", "<>"]);

/** Find the closing quote for a string literal or quoted sheet name starting at `start`, skipping doubled escapes. */
function skipQuoted(text, start, quote) {
  for (let i = start + 1; i < text.length; i++) {
    if (text[i] === quote) {
      if (text[i + 1] === quote) i += 1;
      else return i;
    }
  }
  return -1;
}

/**
 * Where the bracket opened at `open` closes, or -1. Text between quotes is skipped.
 * isExpression() refuses a half-written string or quoted sheet name before this is called,
 * so every quote here has its pair and the search always finds it.
 */
function closing(text, open) {
  let depth = 0;
  for (let i = open; i < text.length; i++) {
    if (text[i] === '"' || text[i] === "'") i = skipQuoted(text, i, text[i]);
    else if (text[i] === "(") depth += 1;
    else if (text[i] === ")" && --depth === 0) return i;
  }
  return -1;
}

/** One operand: a number, cell, sheet ref, string, boolean, table ref, named range (in an expression), call, or bracketed expression. */
function isOperand(text, { allowBareName = false } = {}) {
  const s = text.trim();
  if (
    LITERAL_NUMBER.test(s) ||
    CELL_REF.test(s) ||
    SHEET_REF.test(s) ||
    STRING_LITERAL.test(s) ||
    BOOL_LITERAL.test(s) ||
    TABLE_REF.test(s) ||
    (allowBareName && NAMED_REF.test(s))
  ) {
    return true;
  }
  const open = s.indexOf("(");
  if (open < 0 || closing(s, open) !== s.length - 1) return false;
  if (FORMULA_CALL.test(s)) return true;
  return open === 0 && isExpression(s.slice(1, -1), { allowBareName: true });
}

/** Operands joined by operators at the top level: "B14-B4", "2*(B3+B4)", 'A1&" of "&B1'. */
function isExpression(text, { allowBareName = false } = {}) {
  let depth = 0;
  let bracketDepth = 0;
  let from = 0;
  let hasOp = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"' || ch === "'") {
      i = skipQuoted(text, i, ch);
      if (i < 0) return false;
    } else if (ch === "(") depth += 1;
    else if (ch === ")") {
      if (--depth < 0) return false;
    } else if (ch === "[") bracketDepth += 1;
    else if (ch === "]") {
      if (--bracketDepth < 0) return false;
    } else if (!depth && !bracketDepth && (OPERATORS.includes(ch) || ch === "@")) {
      const before = text.slice(from, i);
      if ((ch === "+" || ch === "-") && SCI_PREFIX.test(before)) continue;
      // A unary sign or implicit intersection "@" at the start or right after an operator: "=+2", "=A1*-1", "=@A1".
      if (!before.trim() && (ch === "+" || ch === "-" || ch === "@")) {
        hasOp = true;
        from = i + 1;
        continue;
      }
      if (ch === "@") return false;
      if (!isOperand(before, { allowBareName: true })) return false;
      hasOp = true;
      if (TWO_CHAR_OPS.has(text.slice(i, i + 2))) i += 1;
      from = i + 1;
    }
  }
  // Balanced brackets, then the operands: checked in this order so an unclosed bracket is
  // refused by the scan that finds it rather than as a side effect of the count.
  return isOperand(text.slice(from), { allowBareName: allowBareName || hasOp }) && depth === 0 && bracketDepth === 0;
}

/**
 * Is this string a formula, or text that happens to begin with "="?
 *
 * Live, 2026-12-01: in four of four workbooks the model wrote its totals with
 * `write_range`, the sheet showed the literal "=SUM(C4:C9)", and the warning the result
 * carried changed nothing. Keeping every "=" string as text protects nothing —
 * `write_formulas` takes any formula anyway — and loses what the model meant, so the
 * shape decides: a call, or an arithmetic expression of references, numbers and
 * operators with balanced brackets, is a formula; "= not applicable" and "=see note"
 * are text.
 *
 *   looksLikeFormula("=SUM(B3:B10)")     → true    looksLikeFormula("=B14-B4") → true
 *   looksLikeFormula("=AVERAGE(B2:B9)") → true    looksLikeFormula("= not applicable") → false
 */
export function looksLikeFormula(value) {
  if (typeof value !== "string") return false;
  const text = value.trim();
  return text.startsWith("=") && isExpression(text.slice(1));
}
