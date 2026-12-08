// Before and after, for the review card (docs/14 §5).
//
// A card is a claim about one action; the diff is the evidence. Both functions are pure
// so the card can be tested without a document: the pane reads "before" from the host
// and hands the two sides here.

const blank = (v) => v === null || v === undefined || v === "";
const same = (a, b) => (blank(a) && blank(b)) || (typeof a === typeof b && String(a) === String(b));
const isFormula = (v) => typeof v === "string" && v.startsWith("=");

/**
 * Cell-by-cell comparison of what is there with what is proposed.
 *
 * @param {Array<Array>|null} before  what the range holds now (null: unknown, or a new sheet)
 * @param {Array<Array>} after        what the change would write
 * @param {{maxRows?: number, maxCols?: number}} [caps]  the pane shows at most 20 × 12
 * @returns {{rows:number, cols:number, shownRows:number, shownCols:number, changed:number,
 *            overwritten:number, formulasOverwritten:number, known:boolean,
 *            cells:Array<Array<{value, was, changed:boolean, formula:boolean, wasFormula:boolean}>>}}
 */
export function gridDiff(before, after, { maxRows = 20, maxCols = 12 } = {}) {
  const matrix = Array.isArray(after) ? after.map((row) => (Array.isArray(row) ? row : [row])) : [];
  const rows = matrix.length;
  const cols = matrix.reduce((n, row) => Math.max(n, row.length), 0);
  const known = Array.isArray(before);
  let changed = 0;
  let overwritten = 0;
  let formulasOverwritten = 0;

  const all = matrix.map((row, r) =>
    Array.from({ length: cols }, (_, c) => {
      const value = row[c] ?? null;
      const was = known ? before[r]?.[c] ?? null : null;
      const differs = known ? !same(was, value) : !blank(value);
      if (differs) {
        changed += 1;
        if (known && !blank(was)) {
          overwritten += 1;
          if (isFormula(was)) formulasOverwritten += 1;
        }
      }
      return { value, was, changed: differs, formula: isFormula(value), wasFormula: isFormula(was) };
    }),
  );

  const shownRows = Math.min(rows, maxRows);
  const shownCols = Math.min(cols, maxCols);
  return {
    rows,
    cols,
    shownRows,
    shownCols,
    changed,
    overwritten,
    formulasOverwritten,
    known,
    cells: all.slice(0, shownRows).map((row) => row.slice(0, shownCols)),
  };
}

/** What a grid change costs, as the sentence that sits above the buttons. */
export function gridWarning(diff) {
  if (!diff.known || !diff.overwritten) return "";
  const cells = `${diff.overwritten} cell${diff.overwritten === 1 ? "" : "s"} that already ${diff.overwritten === 1 ? "has" : "have"} content`;
  if (!diff.formulasOverwritten) return `Replaces ${cells}.`;
  const formulas = `${diff.formulasOverwritten} formula${diff.formulasOverwritten === 1 ? "" : "s"}`;
  return diff.formulasOverwritten === diff.overwritten ? `Replaces ${formulas}.` : `Replaces ${cells}, including ${formulas}.`;
}

/**
 * Word-level diff: the longest run of words both sides share stays, the rest is marked.
 *
 * @returns {Array<{op:"same"|"del"|"ins", text:string}>}  in reading order; joining the
 *          "same" + "ins" texts gives `after`, "same" + "del" gives `before`
 */
export function wordDiff(before, after, { maxWords = 500 } = {}) {
  const rawBefore = String(before ?? "");
  const rawAfter = String(after ?? "");
  if (rawBefore === rawAfter) return rawBefore ? [{ op: "same", text: rawBefore }] : [];
  const a = tokens(rawBefore);
  const b = tokens(rawAfter);

  // Trim identical leading/trailing tokens before applying maxWords so small edits
  // inside long paragraphs still produce a precise word-level diff.
  let prefix = 0;
  while (prefix < a.length && prefix < b.length && a[prefix] === b[prefix]) prefix += 1;
  let suffix = 0;
  while (
    suffix < a.length - prefix &&
    suffix < b.length - prefix &&
    a[a.length - 1 - suffix] === b[b.length - 1 - suffix]
  ) {
    suffix += 1;
  }

  const out = [];
  const push = (op, text) => {
    const last = out[out.length - 1];
    if (last && last.op === op) last.text += text;
    else out.push({ op, text });
  };

  if (prefix) push("same", a.slice(0, prefix).join(""));
  const midA = a.slice(prefix, a.length - suffix);
  const midB = b.slice(prefix, b.length - suffix);

  // Too long to compare word by word in a pane: say what was replaced, whole.
  if (midA.length > maxWords || midB.length > maxWords) {
    if (midA.length) push("del", midA.join(""));
    if (midB.length) push("ins", midB.join(""));
  } else {
    // Longest common subsequence, by table.
    const width = midB.length + 1;
    const table = new Uint16Array((midA.length + 1) * width);
    for (let i = midA.length - 1; i >= 0; i--) {
      for (let j = midB.length - 1; j >= 0; j--) {
        table[i * width + j] =
          midA[i] === midB[j]
            ? table[(i + 1) * width + j + 1] + 1
            : Math.max(table[(i + 1) * width + j], table[i * width + j + 1]);
      }
    }

    let i = 0;
    let j = 0;
    while (i < midA.length && j < midB.length) {
      if (midA[i] === midB[j]) {
        push("same", midA[i]);
        i += 1;
        j += 1;
      } else if (table[(i + 1) * width + j] >= table[i * width + j + 1]) {
        push("del", midA[i++]);
      } else {
        push("ins", midB[j++]);
      }
    }
    while (i < midA.length) push("del", midA[i++]);
    while (j < midB.length) push("ins", midB[j++]);
  }

  if (suffix) push("same", a.slice(a.length - suffix).join(""));
  return out;
}

/** Words and the spaces between them, so the pieces join back into the original text. */
function tokens(text) {
  return text.match(/\s+|[^\s]+/g) ?? [];
}
