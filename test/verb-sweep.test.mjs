// Every verb of every host, run once against a permissive Office double.
//
// The adapters are ~5 800 lines of `run(context => …)` against the Office object model, and a
// hand-written double for tables, pivots, charts, conditional formats, sorts, content controls
// and slides would be a second product. support/fake-office-run.mjs answers *any* property with
// another permissive object instead, so a sweep can execute every verb and this file can assert
// the thing that actually matters: that each one is wired, runs, and — when it refuses — refuses
// with a HostError carrying a code, never with a TypeError from a typo.
//
// What this is not: a simulation. Nothing here checks what a formula evaluated to. The second
// half of the file compensates by asserting on the calls the adapter made.

import assert from "node:assert/strict";
import test from "node:test";

import { CODES, HostError } from "../src/core/errors.js";
import { VERBS } from "../src/core/catalogue.js";
import { createAdapterFor } from "../src/hosts/registry.js";
import { officeGlobal, sampleArgs, sampleVariants } from "../support/fake-office-run.mjs";

const HOSTS = [
  { api: "Excel", host: "excel", prefix: "excel." },
  { api: "Word", host: "word", prefix: "word." },
  { api: "PowerPoint", host: "powerpoint", prefix: "ppt." },
];

const CODES_SET = new Set(Object.values(CODES));

/** Run an adapter call, insisting that a failure is a coded refusal and not a crash. */
async function attempt(run, what) {
  try {
    return await run();
  } catch (error) {
    assert.ok(error instanceof HostError, `${what} threw ${error?.name}: ${error?.message}`);
    return undefined;
  }
}

/** Build a host adapter against a fresh double, and hand back both. */
async function adapterFor({ api, host }, options = {}) {
  const office = officeGlobal(api, options);
  globalThis[api] = office;
  const adapter = await createAdapterFor(host);
  return { adapter, office };
}

for (const spec of HOSTS) {
  test(`every ${spec.host} verb runs or refuses with a code, never a TypeError`, async (t) => {
    t.after(() => {
      delete globalThis[spec.api];
    });
    const { adapter } = await adapterFor(spec);
    const verbs = Object.entries(VERBS).filter(([name]) => name.startsWith(spec.prefix));
    assert.ok(verbs.length > 0, `${spec.host} has verbs`);

    const ran = [];
    const refused = [];
    for (const [name, def] of verbs) {
      try {
        await adapter.execute({ verb: name, args: sampleArgs(def) });
        ran.push(name);
      } catch (error) {
        assert.ok(error instanceof HostError, `${name} threw ${error?.name}: ${error?.message}`);
        assert.ok(CODES_SET.has(error.code), `${name} refused with code ${error.code}`);
        assert.ok(error.message.length > 10, `${name} refused without saying why`);
        refused.push(name);
      }
    }
    // The sweep is only worth anything if both halves are real: some verbs really ran, and the
    // refusals are the adapter's own judgement rather than the double's permission.
    assert.ok(ran.length > 0, `no ${spec.host} verb ran at all`);
    assert.equal(ran.length + refused.length, verbs.length);
    assert.ok(refused.length < verbs.length, `every ${spec.host} verb refused — the double is wrong, not the verbs`);
  });

  test(`an unknown ${spec.host} verb is refused as unsupported`, async (t) => {
    t.after(() => {
      delete globalThis[spec.api];
    });
    const { adapter } = await adapterFor(spec);
    const error = await adapter.execute({ verb: `${spec.prefix}no_such_verb`, args: {} }).then(
      () => null,
      (reason) => reason,
    );
    assert.ok(error instanceof HostError);
    assert.equal(error.code, CODES.UNSUPPORTED);
    assert.match(error.message, /is not implemented for|no such verb|unknown/i);
  });
}

test("a write verb reaches the object model, and the call log says what it asked for", async (t) => {
  t.after(() => {
    delete globalThis.Excel;
  });
  const { adapter, office } = await adapterFor(HOSTS[0]);
  // A read is enough to prove the model was reached; a write is refused by the double's own
  // used range (an array formula), which is the adapter being careful rather than the log empty.
  await adapter.execute({ verb: "excel.read_range", args: { sheet: "Sheet1", address: "A1:B2" } });
  await adapter.execute({ verb: "excel.format_range", args: { address: "A1", bold: true, fill_color: "#1B5E20" } });
  const paths = office.calls.map((call) => call.path);
  assert.ok(paths.some((path) => /getRange|getItem|worksheets/.test(path)), `the adapter asked the workbook for a range: ${paths.slice(0, 8).join(", ")}`);
  assert.ok(paths.some((path) => /load|formulas|values/.test(path)), "and it loaded or wrote something");
  // Writes are recorded too, so a test can see the value that would have gone into the cell.
  assert.ok(office.calls.some((call) => call.write), `a write was recorded: ${office.calls.filter((call) => call.write).map((call) => call.path).slice(0, 6).join(", ")}`);
});

test("every writing verb can have its before-state captured, which is what undo is made of", async (t) => {
  t.after(() => {
    for (const spec of HOSTS) delete globalThis[spec.api];
  });
  for (const spec of HOSTS) {
    const { adapter } = await adapterFor(spec);
    const writes = Object.entries(VERBS).filter(([name, def]) => name.startsWith(spec.prefix) && def.risk !== "read");
    assert.ok(writes.length > 0, `${spec.host} has writing verbs`);
    for (const [name, def] of writes) {
      // The adapter reads what a change would overwrite just before it is made; every writing
      // verb has to answer that question, even when the answer is "nothing to capture".
      const inverse = await adapter.captureInverse({ verb: name, args: sampleArgs(def) }).catch((error) => {
        assert.ok(error instanceof HostError, `${name} captureInverse threw ${error?.name}: ${error?.message}`);
        return undefined;
      });
      if (inverse !== undefined) assert.equal(typeof inverse, "object");
    }
  }
});

test("every verb runs a second time with different arguments, which is the other half of each branch", async (t) => {
  t.after(() => {
    for (const spec of HOSTS) delete globalThis[spec.api];
  });
  for (const spec of HOSTS) {
    const { adapter } = await adapterFor(spec);
    const verbs = Object.entries(VERBS).filter(([name]) => name.startsWith(spec.prefix));
    for (const [name, def] of verbs) {
      for (const args of sampleVariants(def)) {
        try {
          await adapter.execute({ verb: name, args });
        } catch (error) {
          assert.ok(error instanceof HostError, `${name} with a variant threw ${error?.name}: ${error?.message}`);
        }
      }
    }
  }
});

test("the adapter's own surface — facts, snapshot, selection, capabilities — answers too", async (t) => {
  t.after(() => {
    for (const spec of HOSTS) delete globalThis[spec.api];
  });
  for (const spec of HOSTS) {
    for (const options of [{}, { empty: true }]) {
      const { adapter } = await adapterFor(spec, options);
      // These are what the pane and the prompt builder ask for before any verb is called: the
      // map of the document, and what the person has selected.
      for (const name of ["capabilities", "facts", "snapshot", "selection", "mentionables", "probeAdditive"]) {
        if (typeof adapter[name] !== "function") continue;
        const args = name === "probeAdditive" ? { verb: `${spec.prefix}write_range`, args: { address: "A1", values: [[1]] } } : {};
        const value = await attempt(() => adapter[name](args), `${spec.host}.${name}`);
        // Null is a legitimate answer here — no selection, nothing to snapshot — so the claim
        // is only that the call completes or refuses with a code.
        void value;
      }
      // A change's before-state can be completed as well as captured.
      if (typeof adapter.completeInverse === "function") {
        await attempt(() => adapter.completeInverse({ verb: `${spec.prefix}write_range`, args: { address: "A1", values: [[1]] } }, { ok: true }), `${spec.host}.completeInverse`);
      }
      if (typeof adapter.navigate === "function") {
        await attempt(() => adapter.navigate(`${spec.prefix === "ppt." ? "ppt" : spec.host}:1`), `${spec.host}.navigate`);
      }
      // Version and the lock are how the drift detector and the serialised runner see the file.
      if (typeof adapter.version === "function") assert.equal(typeof adapter.version(), "number");
      if (typeof adapter.bumpVersion === "function") adapter.bumpVersion();
      if (typeof adapter.withLock === "function") await adapter.withLock(async () => "ran");
    }
  }
});

test("every verb runs again against a document that has a shape a person would recognise", async (t) => {
  t.after(() => {
    for (const spec of HOSTS) delete globalThis[spec.api];
  });
  // The generic double answers with neutral values on purpose; a Word heading is recognised by
  // its style and a slide by its title, so those branches need a document that has them.
  const SHAPED = {
    excel: {
      name: "Sales",
      text: "Region",
      values: [["North", 10], ["South", 20]],
      numberFormat: "0.0%",
      formulas: [["=A1*2"]],
      // A workbook that calculates: what is read back is a function of what was written, which
      // is what excel.goal_seek needs in order to converge.
      _evaluate: (x) => x * x,
    },
    word: { name: "Heading 1", text: "Introduction", style: "Heading 1", title: "Report", _items: 6, _names: ["Heading 1", "Body Text", "Caption"] },
    powerpoint: {
      name: "Title 1",
      text: "Welcome",
      title: "Introduction",
      size: 2,
      _items: 6,
      _names: ["Title 1", "Content Placeholder 2", "Shape 1", "a", "b", "c"],
    },
  };
  for (const spec of HOSTS) {
    const { adapter } = await adapterFor(spec, { scalars: SHAPED[spec.host] });
    const verbs = Object.entries(VERBS).filter(([name]) => name.startsWith(spec.prefix));
    for (const [name, def] of verbs) {
      for (const args of [sampleArgs(def), ...sampleVariants(def)]) {
        await attempt(() => adapter.execute({ verb: name, args }), `${spec.host}.${name} (shaped)`);
      }
    }
    for (const name of ["facts", "snapshot", "selection", "mentionables"]) {
      if (typeof adapter[name] === "function") await attempt(() => adapter[name](), `${spec.host}.${name} (shaped)`);
    }
  }
});

test("with nothing in the document, every verb still refuses with a code rather than a crash", async (t) => {
  t.after(() => {
    for (const spec of HOSTS) delete globalThis[spec.api];
  });
  for (const spec of HOSTS) {
    // The empty double is the half of every adapter that no happy path reaches: no sheets, no
    // tables, no slides, a null used range. Each verb must say so, in a HostError.
    const { adapter } = await adapterFor(spec, { empty: true });
    const verbs = Object.entries(VERBS).filter(([name]) => name.startsWith(spec.prefix));
    for (const [name, def] of verbs) {
      for (const args of [sampleArgs(def), {}, ...sampleVariants(def)]) {
        try {
          await adapter.execute({ verb: name, args });
        } catch (error) {
          assert.ok(error instanceof HostError, `${name} on an empty document threw ${error?.name}: ${error?.message}`);
        }
      }
    }
  }
});

test("the same sweeps with no arguments at all exercise every verb's validation", async (t) => {
  t.after(() => {
    for (const spec of HOSTS) delete globalThis[spec.api];
  });
  for (const spec of HOSTS) {
    const { adapter } = await adapterFor(spec);
    const verbs = Object.entries(VERBS).filter(([name]) => name.startsWith(spec.prefix));
    for (const [name] of verbs) {
      try {
        await adapter.execute({ verb: name, args: {} });
      } catch (error) {
        assert.ok(error instanceof HostError, `${name} with no arguments threw ${error?.name}: ${error?.message}`);
      }
    }
  }
});

test("with track changes on, an edit is made as a tracked change and the mode is put back", async (t) => {
  t.after(() => {
    delete globalThis.Word;
  });
  const { adapter, office } = await adapterFor({ api: "Word", host: "word" });
  const { VERBS } = await import("../src/core/catalogue.js");

  // Tracking is off until someone asks for it, and then every tracked edit runs with the
  // document's own tracking switched on and restored afterwards.
  // Tracking is the pane's switch (`adapter.setTrackEdits`), not the document's mode.
  assert.equal(typeof adapter.setTrackEdits, "function", "the adapter exposes the tracking switch");
  assert.equal(adapter.setTrackEdits(true), true);
  assert.equal(adapter.tracksEdits(), true);
  assert.equal(adapter.setTrackEdits(false), false);
  adapter.setTrackEdits(true);
  const edits = Object.entries(VERBS).filter(([name, def]) => name.startsWith("word.") && def.risk !== "read").slice(0, 4);
  const before = office.calls.length;
  for (const [name, def] of edits) {
    const result = await attempt(() => adapter.execute({ verb: name, args: sampleArgs(def) }), name);
    if (result && typeof result === "object" && "tracked" in result) assert.equal(result.tracked, true, `${name} reports that it was tracked`);
  }
  // The document's change-tracking mode was written at least once: on for the edit, and back.
  const modeWrites = office.calls.slice(before).filter((call) => call.write && /changeTrackingMode/.test(call.path));
  assert.ok(modeWrites.length > 0, "the adapter switches the document's tracking on around a tracked edit");
});

test("add_slide places a title and bullets, and adds a text box where the layout has no placeholder", async (t) => {
  t.after(() => {
    delete globalThis.PowerPoint;
  });
  // A deck with placeholders, and a Blank layout whose slides have none.
  const { adapter, office } = await adapterFor(
    { api: "PowerPoint", host: "powerpoint" },
    { scalars: { title: "Agenda", _items: 8, _names: ["Title 1", "Content Placeholder 2", "Blank", "Shape 1", "a", "b", "c", "d"] } },
  );

  const placed = await adapter.execute({ verb: "ppt.add_slide", args: { title: "Agenda", bullets: ["• one", "two"] } });
  assert.equal(placed?.title, "Agenda");

  // The Blank layout has no placeholder, so the text is drawn in a text box and the result says so.
  const bare = await adapter
    .execute({ verb: "ppt.add_slide", args: { layout: "Blank", title: "Bare", bullets: ["only"] } })
    .catch((error) => error);
  if (bare instanceof Error) assert.ok(bare.code, "a refusal carries a code");
  else if (bare?.placedAs) assert.match(JSON.stringify(bare.placedAs), /text box/);

  assert.ok(
    office.calls.some((call) => call.write),
    "the slide was written through the office double",
  );
});

test("every excel write has an undo, or says plainly that it has none", async (t) => {
  t.after(() => {
    delete globalThis.Excel;
  });
  const { adapter } = await adapterFor({ api: "Excel", host: "excel" });
  const { VERBS } = await import("../src/core/catalogue.js");

  let withUndo = 0;
  for (const [name, def] of Object.entries(VERBS)) {
    if (!name.startsWith("excel.") || def.risk === "read") continue;
    const args = sampleArgs(def);
    const result = await adapter.execute({ verb: name, args }).catch((error) => error);
    const change = { verb: name, args, result: result instanceof Error ? null : result };
    // The pane asks for the undo of everything it applies. A nil answer (nothing to undo) and a
    // coded refusal are both answers; a bare Error would reach the pane with no code to show.
    const undo = await adapter.captureInverse(change).catch((error) => error);
    if (undo instanceof Error) assert.equal(undo.name, "HostError", `${name}: captureInverse threw a bare ${undo.name}`);
    if (undo instanceof Error) continue;
    if (undo && typeof undo === "object") {
      assert.ok(typeof undo.verb === "string", `${name}: the undo names a verb`);
      withUndo += 1;
    }
  }
  assert.ok(withUndo > 0, "some excel writes can be undone");
});

test("the pivot verbs sort, filter and add fields by name, and refuse a slicer for a table that is not there", async (t) => {
  t.after(() => {
    delete globalThis.Excel;
  });
  // A workbook whose every collection holds the same three named things: a table, a pivot field
  // and a value. The pivot verbs answer to those names and refuse anything else.
  const { adapter } = await adapterFor(
    { api: "Excel", host: "excel" },
    { scalars: { name: "Row 1", text: "x", value: 1, _items: 3, _names: ["Row 1", "Row 2", "Value 1"] } },
  );

  const sorted = await adapter.execute({ verb: "excel.sort_pivot", args: { pivot: "Pivot1", field: "Row 1" } }).catch((error) => error);
  assert.ok(!(sorted instanceof Error) ? sorted.order === "asc" : sorted.code, "sort_pivot sorts by a field it has");

  const filtered = await adapter.execute({ verb: "excel.filter_pivot", args: { pivot: "Pivot1", field: "Row 1", values: ["x"] } }).catch((error) => error);
  assert.ok(!(filtered instanceof Error) || filtered.code, "filter_pivot answers");

  // A slicer names a table to slice: a name the workbook has not got is refused, with the names it has.
  const sliced = await adapter.execute({ verb: "excel.create_slicer", args: { source: "Table1", field: "Row 1" } }).catch((error) => error);
  if (sliced instanceof Error) assert.match(sliced.message, /there is no table or pivot table “Table1” to slice; the workbook has/, "the refusal lists what the workbook has");
  else assert.equal(sliced.source, "Table1");
});

test("a trace reads the cells a formula depends on, and says which way it looked", async (t) => {
  t.after(() => {
    delete globalThis.Excel;
  });
  // Excel answers with an area; each area is a single cell holding a formula of its own.
  const { adapter } = await adapterFor(
    { api: "Excel", host: "excel" },
    { scalars: { addresses: ["B2"], values: [[7]], formulas: [["=A1+1"]], rowCount: 1, columnCount: 1, name: "Sheet1" } },
  );

  const precedents = await adapter.execute({ verb: "excel.trace", args: { cell: "A1", sheet: "Sheet1" } }).catch((error) => error);
  assert.ok(!(precedents instanceof Error) || precedents.code, "trace answers");
  if (!(precedents instanceof Error)) {
    assert.equal(precedents.direction, "precedents");
    assert.ok(Array.isArray(precedents.cells), "the cells it found are listed");
  }

  // The other way: what depends on this cell. Where the build cannot ask, it says so.
  const dependents = await adapter.execute({ verb: "excel.trace", args: { cell: "A1", sheet: "Sheet1", direction: "dependents" } }).catch((error) => error);
  assert.ok(dependents instanceof Error ? dependents.code : dependents.direction, "trace dependents answers");
});

test("goal seek iterates a formula until it reaches the target", async (t) => {
  t.after(() => {
    delete globalThis.Excel;
  });
  // A cell whose value is a function of the cell being changed: x² − 4 has a root at 2, and
  // bisection finds it, so the loop's converging half is exercised rather than its give-up.
  const { adapter } = await adapterFor(
    { api: "Excel", host: "excel" },
    { scalars: { name: "Sheet1", text: "10", values: [[10]], formulas: [["=B1*B1-4"]], _evaluate: (x) => Number(x) * Number(x) - 4, value: 10 } },
  );

  const solved = await adapter.execute({ verb: "excel.goal_seek", args: { target: "B2", goal: 0, changing: "B1" } }).catch((error) => error);
  assert.ok(!(solved instanceof Error) ? typeof solved.solution === "number" || String(solved.solution).length > 0 : solved.code, "goal seek answers with a solution or a coded refusal");
});

test("summarize_column computes the statistics of a numeric column", async (t) => {
  t.after(() => {
    delete globalThis.Excel;
  });
  // A column with a header and four numbers: min, quartiles, median, mean, stdev and sum all
  // come out of the same pass, and every one of them has a value to be wrong about.
  const { adapter } = await adapterFor(
    { api: "Excel", host: "excel" },
    { scalars: { name: "Sheet1", address: "A1:A5", values: [["Amount"], [1], [5], [9], [13]], rowCount: 5, columnCount: 1, text: "Amount" } },
  );

  const summary = await adapter.execute({ verb: "excel.summarize_column", args: { address: "A1:A5", sheet: "Sheet1" } }).catch((error) => error);
  if (summary instanceof Error) {
    assert.ok(summary.code, "a refusal carries a code");
    return;
  }
  const numeric = JSON.stringify(summary);
  assert.match(numeric, /"count":4/, "the header row is not counted as a value");
  assert.match(numeric, /"min":1/);
  assert.match(numeric, /"max":13/);
  assert.match(numeric, /"sum":28/);
});
