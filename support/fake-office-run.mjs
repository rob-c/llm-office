// A permissive Office.js double: every object, every method, and a record of what was asked.
//
// The host adapters are the one part of this repository that cannot be driven from a handful of
// fixtures: src/hosts/excel/index.js and its siblings are ~5 800 lines of `run(context => …)`
// against the Office object model — tables, pivots, charts, conditional formats, sorts,
// content controls, slides. Writing a double by hand for each of those objects would be a second
// product. This is the other way round: a proxy answers *any* property with another permissive
// object, so every line of an adapter can be executed, and the assertions are about the calls
// that were made rather than about Excel's semantics.
//
// What it is for: a sweep over the whole catalogue, proving that every verb in every host is
// wired, runs, and fails with a HostError rather than a TypeError — and, incidentally, taking
// the adapters' line coverage from a fifth to most of it.
//
// What it is NOT: a simulation. Nothing here validates a range, evaluates a formula, or keeps a
// cell. A test that needs to know *what* was written should assert on `calls`.

const SCALARS = {
  address: "Sheet1!A1:B2",
  name: "Sheet1",
  id: "id-1",
  text: "some text",
  textFrame: null,
  style: "TableStyleMedium2",
  color: "#1B5E20",
  items: null,
  rows: null,
  columns: null,
  values: [
    ["a", "b"],
    ["c", "d"],
  ],
  formulas: [
    ["a", "b"],
    ["c", "d"],
  ],
  numberFormat: "General",
  rowCount: 2,
  columnCount: 2,
  count: 1,
  length: 1,
  position: 0,
  visibility: "Visible",
  index: 0,
  width: 100,
  height: 40,
  left: 0,
  top: 0,
  title: "",
  isNullObject: false,
  // A range is not part of a spilled array formula unless a test says so: `hasSpill: false`
  // is what lets a write go ahead, and it is the answer Office gives for an ordinary range.
  hasSpill: false,
  rowIndex: 0,
  columnIndex: 0,
  valueTypes: [["String"]],
  fontSize: 11,
  currentRegion: null,
  href: "",
  slideNumber: 1,
  type: "bar",
  source: null,
  isNull: false,
  state: "On",
  saved: true,
  size: 1,
  visibilityState: "Visible",
  id_: "",
};

/**
 * A proxy that answers every property with either a plausible scalar or another permissive
 * object, and records every method call as `{ path, args }`.
 *
 * @param {object} [o]
 * @param {string[]} [o.path]   the path this object was reached by, for the call log
 * @param {Array} [o.calls]     the call log
 * @param {number} [o.depth]    how deep the proxy chain may go before it stops recursing
 */
export function permissive(path = ["context"], calls = [], depth = 0, empty = false, overrides = null) {
  return proxyFor(path, calls, depth, empty, overrides);
}

function proxyFor(path, calls, depth, empty = false, overrides = null) {
  const target = function officeObject() {};
  const at = path.join(".");

  const handler = {
    get(_target, key) {
      if (typeof key === "symbol") {
        if (key === Symbol.toPrimitive) return () => at;
        return undefined;
      }
      // A proxy must not look like a promise, or `await` would try to resolve it.
      if (key === "then" || key === "catch" || key === "finally") return undefined;
      if (key === "__path") return at;
      if (key === "toString" || key === "valueOf") return () => at;

      // The two calls that must not recurse: load() is a request for later, and sync() is the
      // point where Office would answer. Both are no-ops here, and both are recorded.
      if (key === "load" || key === "track" || key === "untrack") {
        return (...args) => {
          calls.push({ path: `${at}.${key}`, args });
          return undefined;
        };
      }
      if (key === "sync") {
        return (...args) => {
          calls.push({ path: `${at}.sync`, args });
          return Promise.resolve();
        };
      }

      // Collections: one element, so a loop over items runs once and terminates — or none at
      // all, which is how the "there is nothing there" half of every adapter branch is reached.
      if (key === "items") {
        if (empty) return [];
        // A collection can be told how many things it holds, and what each is called: a slide
        // with three named shapes is how the geometry verbs (align, distribute, reorder,
        // cover-check) reach the half of their code that needs more than one shape.
        const howMany = Number(overrides?._items ?? 0) || 1;
        return Array.from({ length: howMany }, (_, index) => {
          const perItem = overrides?._names?.[index] === undefined ? null : { ...overrides, name: overrides._names[index] };
          return proxyFor([...path, `items[${index}]`], calls, depth + 1, empty, perItem ?? overrides);
        });
      }
      if (key === "length") return empty ? 0 : 1;
      if (key === "isNullObject" || key === "isNull") return empty;
      // A fixture's own answer comes first: text, values and formulas are the three a shaped
      // double most often names (a Word heading, a range of numbers, a formula), and answering
      // them from the generic defaults first made most fixtures silently inert.
      if (overrides && key === "values" && typeof overrides._evaluate === "function") {
        return [[overrides._evaluate(overrides._state?.last ?? 0)]];
      }
      if (overrides && key in overrides) return overrides[key];
      if (key === "text") return empty ? "" : SCALARS.text;
      if (key === "values") return empty ? [] : SCALARS.values;
      if (key === "formulas") return empty ? [] : SCALARS.formulas;
      if (key === "rowCount" || key === "columnCount") return empty ? 0 : 2;
      if (key in SCALARS && SCALARS[key] !== null) return SCALARS[key];

      // Everything else is another object — which is also callable, so `x.workbook` and
      // `x.getRange("A1")` are the same shape here — and the chain may go no deeper than this.
      if (depth > 12) return undefined;
      return proxyFor([...path, key], calls, depth + 1, empty, overrides);
    },
    apply(_target, _thisArg, args) {
      calls.push({ path: at, args });
      if (depth > 12) return undefined;
      return proxyFor([...path, "()"], calls, depth + 1, empty, overrides);
    },
    // Office objects are written to (`table.name = "…"`, `range.formulas = [...]`): record the
    // write and let it happen, or an adapter that sets a property would throw here.
    set(_target, key, value) {
      calls.push({ path: `${at}.${String(key)}`, args: [value], write: true });
      // A double given _evaluate remembers what was written, so a later read can be a function
      // of it: that is how a solver such as goal seek reaches its answer here.
      if (key === "values" && overrides) {
        overrides._state ??= { last: 0 };
        overrides._state.last = Number(value?.[0]?.[0] ?? 0);
      }
      return true;
    },
    has() {
      return true;
    },
  };
  return new Proxy(target, handler);
}

/**
 * An Office global (Excel, Word or PowerPoint) whose `run` hands the callback a permissive
 * context, plus the call log.
 *
 * @param {string} [name] the global's name, for the log paths
 * @param {object} [o]
 * @param {boolean} [o.empty]   no sheets, no slides, a null used range: the "nothing there" half
 * @param {object} [o.scalars]  properties to answer with, for host-shaped fixtures (a Word style,
 *                              a slide title) — the generic defaults are deliberately neutral
 */
export function officeGlobal(name = "Excel", { empty = false, scalars = null } = {}) {
  const calls = [];
  const context = permissive([`${name}.context`], calls, 0, empty, scalars);
  return {
    calls,
    context,
    run: async (callback) => callback(context),
    RichAPI: {
      Error: class RichApiError extends Error {},
    },
  };
}

/**
 * Arguments for a verb, from the parameter schema the catalogue declares: a string where a
 * string is wanted, a number where a number is, and the first enum value where one is listed.
 *
 * @param {object} def a catalogue entry (see core/verbs.js)
 * @returns {object}
 */
export function sampleArgs(def = {}) {
  const args = {};
  for (const [name, spec] of Object.entries(def.parameters ?? {})) {
    args[name] = sampleValue(name, spec);
  }
  return args;
}

/**
 * Two more argument sets for a verb: one that leans the other way on every choice the schema
 * offers (a different enum value, a boolean the other way round, one row instead of two), and
 * one that names only what the verb requires. Between them the branches a verb takes on what it
 * was given are both walked.
 *
 * @param {object} def a catalogue entry
 * @returns {object[]}
 */
export function sampleVariants(def = {}) {
  const parameters = Object.entries(def.parameters ?? {});
  const sets = [];

  // Every enum value once, with the rest of the arguments as they were: a verb that accepts
  // "chart_type" or "location" has a branch per value, and only the first and last are useful.
  for (const [name, spec] of parameters) {
    if (!Array.isArray(spec.enum)) continue;
    for (const value of spec.enum) {
      sets.push({ ...sampleArgs(def), [name]: value });
    }
  }

  // One set leaning the other way on every choice at once (the last enum value, the other
  // boolean, one row rather than two).
  const flipped = {};
  for (const [name, spec] of parameters) {
    if (Array.isArray(spec.enum) && spec.enum.length > 1) flipped[name] = spec.enum[spec.enum.length - 1];
    else if (spec.type === "boolean") flipped[name] = false;
    else if (spec.type === "number" || spec.type === "integer") flipped[name] = 1;
    else if (spec.type === "array") flipped[name] = [[1]];
    else flipped[name] = "B2:C3";
  }
  sets.push(flipped);

  // Only what the verb requires: the "everything optional was left out" half.
  const minimal = {};
  for (const [name, spec] of parameters) if ((def.required ?? []).includes(name)) minimal[name] = sampleValue(name, spec);
  sets.push(minimal);

  return sets;
}

function sampleValue(name, spec = {}) {
  if (Array.isArray(spec.enum) && spec.enum.length) return spec.enum[0];
  switch (spec.type) {
    case "number":
    case "integer":
      // A chart is sized in points (160–960 wide, 120–540 high), so a width of 2 is refused;
      // anything that names a size gets a plausible one.
      if (/width|height/i.test(name)) return /height/i.test(name) ? 300 : 480;
      return /rows|count|max|limit|size|index|font/i.test(name) ? 2 : 1;
    case "boolean":
      return true;
    case "array":
      // A list argument is usually a list of names (shapes, paragraphs, sheets), and an
      // array-typed list is a grid of values.
      // A chart's series is a list of objects whose values must outnumber nothing: as many as
      // there are categories, or the verb refuses before it draws anything.
      if (/series/i.test(name) || spec.items?.type === "object") return [{ name: "Series 1", values: [1, 2, 3] }];
      // A list of colours is a list of colours: names there are refused one by one.
      if (/colou?rs?|fills?|palette/i.test(name)) return ["#1B5E20", "#0D47A1", "#B71C1C"];
      return spec.items?.type === "array" ? [["a", "b"], ["c", "d"]] : ["a", "b", "c"];
    case "object":
      // A chart series is the one object argument with a shape the host checks: a name and
      // the same number of values as there are categories, or the verb refuses.
      return /series|dataset/i.test(name) ? { name: "Series 1", values: [1, 2, 3] } : {};
    default:
      return sampleString(name);
  }
}

function sampleString(name) {
  if (/address|range|cell|target|area|source/i.test(name)) return "A1:B2";
  if (/sheet|worksheet/i.test(name)) return "Sheet1";
  if (/table/i.test(name)) return "Table1";
  // A chart's *type* is an enum-ish word, while a chart's *name* is a label: the arguments
  // generated here are meant to be accepted, so the type has to be one Excel knows.
  if (/chart_?type|^type$/i.test(name)) return "column";
  if (/chart/i.test(name)) return "Chart 1";
  if (/pivot/i.test(name)) return "Pivot1";
  if (/shape|name|id/i.test(name)) return "Shape 1";
  if (/color|colour|fill|font|outline|accent|border|background/i.test(name)) return "#1B5E20";
  if (/formula/i.test(name)) return "=SUM(A1:A2)";
  if (/text|body|content|html|markdown|value/i.test(name)) return "hello";
  if (/style/i.test(name)) return "TableStyleMedium2";
  if (/path|file|url/i.test(name)) return "https://example.test/x.png";
  if (/layout/i.test(name)) return "Title 1";
  if (/slide/i.test(name)) return "1";
  return "x";
}
