// The four modes, against real verbs from all four hosts.
//
// policy.test.mjs checks the decision table by risk class; this file checks what the decision
// *does*: whether the host was called, whether a change is waiting for the person, and what the
// refusal says. It is the difference between "read-only refuses writes" as a rule and as a
// behaviour, and it is the promise the settings screen makes to somebody about to let a model
// touch their document.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { Changeset, createActionRunner } from "../src/core/changeset.js";
import { CODES } from "../src/core/errors.js";
import { VERBS } from "../src/core/catalogue.js";

/** A host that records what it was asked to do; `probe` decides whether cells look occupied. */
function host(kind, { probe = { empty: true }, fail = null } = {}) {
  const executed = [];
  let version = 1;
  return {
    kind,
    executed,
    version: () => version,
    withLock: async (fn) => fn(),
    probeAdditive: async () => probe,
    captureInverse: async (change) => ({ verb: change.verb, args: {} }),
    completeInverse: (change) => change.inverse,
    execute: async ({ verb, args }) => {
      if (fail) throw Object.assign(new Error(fail.message), { code: fail.code });
      executed.push({ verb, args });
      if (VERBS[verb]?.risk !== "read") version += 1;
      return { ok: true };
    },
  };
}

function runner(kind, mode, options = {}) {
  const adapter = host(kind, options);
  const changeset = new Changeset();
  const run = createActionRunner({ adapter, changeset, mode, ...options }).run;
  return { adapter, changeset, run };
}

/** The verb, its args, and the risk the catalogue gives it — asserted so a reclassification fails loudly. */
const CASES = {
  excel: {
    read: ["excel.read_range", { address: "A1:B2" }, "read"],
    additive: ["excel.add_sheet", { name: "Summary" }, "additive"],
    overwrite: ["excel.write_range", { address: "A1", values: [[1]] }, "overwrite"],
    destructive: ["excel.clear_range", { address: "A1:B2" }, "destructive"],
  },
  word: {
    read: ["word.read_paragraphs", { start: 0, count: 2 }, "read"],
    additive: ["word.insert_page_break", {}, "additive"],
    overwrite: ["word.replace_selection", { text: "x" }, "overwrite"],
    destructive: ["word.delete_range", { target: "selection" }, "destructive"],
  },
  powerpoint: {
    read: ["ppt.read_document_stats", {}, "read"],
    additive: ["ppt.add_slide", { layout: "Title and Content" }, "additive"],
    overwrite: ["ppt.set_shape_text", { slide: 0, shape: "Title 1", text: "x" }, "overwrite"],
    destructive: ["ppt.delete_slide", { slide: 0 }, "destructive"],
  },
  outlook: {
    read: ["outlook.read_message", {}, "read"],
    additive: ["outlook.set_categories", { add: ["Client"] }, "overwrite"],
    overwrite: ["outlook.set_body", { body: "x" }, "overwrite"],
    destructive: null,
  },
};

for (const [hostKind, kinds] of Object.entries(CASES)) {
  for (const [kind, entry] of Object.entries(kinds)) {
    if (!entry) continue;
    const [verb, args, declared] = entry;

    test(`${verb} is declared ${declared}, which is what the modes act on`, () => {
      assert.equal(VERBS[verb].risk, declared);
    });

    test(`${verb} in read-only: refused, and the host is never called`, async () => {
      const { adapter, run } = runner(hostKind, "read-only");
      if (kind === "read") {
        await run(verb, args);
        assert.equal(adapter.executed.length, 1, "a read is always allowed");
        return;
      }
      await assert.rejects(() => run(verb, args), (err) => {
        assert.equal(err.code, CODES.POLICY);
        if (VERBS[verb].risk === "read") return true;
        assert.match(err.message, /editing is switched off \(read-only mode\)|\(.*\) is not permitted in read-only mode/);
        return true;
      });
      assert.equal(adapter.executed.length, 0, "nothing reached the document");
    });

    test(`${verb} in review: queued for the person, and the host is never called`, async () => {
      const { adapter, changeset, run } = runner(hostKind, "review");
      if (kind === "read") return;
      const result = await run(verb, args);
      assert.equal(result.queued, true);
      assert.equal(changeset.pending.length, 1);
      assert.equal(adapter.executed.length, 0);
    });

    test(`${verb} in yolo: applied unless it destroys something`, async () => {
      const { adapter, changeset, run } = runner(hostKind, "yolo");
      if (kind === "read") return;
      const result = await run(verb, args);
      if (PERMANENT.test(declared)) {
        assert.equal(result.queued, true, "an irreversible loss still asks, even in yolo");
        assert.equal(adapter.executed.length, 0);
      } else {
        assert.equal(result.applied, true);
        assert.equal(adapter.executed.length, 1);
        assert.equal(changeset.applied.length, 1, "it stays in the changeset so it can be undone");
      }
    });
  }
}

const PERMANENT = /^(destructive|structural)$/;

// ─────────────────────────────────────────────────────── append mode's two answers

test("append applies what adds to the document and asks about what replaces it", async () => {
  const adding = runner("excel", "append");
  const added = await adding.run("excel.add_sheet", { name: "Summary" });
  assert.equal(added.applied, true, "a new sheet adds, so it applies at once");

  const replacing = runner("excel", "append");
  const replaced = await replacing.run("excel.write_range", { address: "A1", values: [[1]] });
  assert.equal(replaced.queued, true);
  assert.equal(replaced.risk, "overwrite");
});

test("an additive write aimed at occupied cells is treated as the overwrite it is", async () => {
  const { run } = runner("excel", "append", { probe: { empty: false } });
  const result = await run("excel.write_range", { address: "A1", values: [[1]] });
  assert.equal(result.queued, true);
  assert.equal(result.risk, "overwrite", "the probe said the cells already hold something");
});

test("append never applies a deletion, because that is the one thing it promises not to", async () => {
  const { run, adapter } = runner("excel", "append");
  const result = await run("excel.clear_range", { address: "A1:B2" });
  assert.equal(result.queued, true);
  assert.equal(adapter.executed.length, 0);
});

// ─────────────────────────────────────────────────────── a step further than the table

test("a change that needs approval carries a preview the person can read", async () => {
  const { changeset, run } = runner("excel", "review");
  await run("excel.write_range", { sheet: "Sales", address: "B2", values: [[1, 2]], why: "totals" });
  assert.equal(changeset.pending[0].preview, "Write 1×2 to Sales!B2");
  assert.equal(changeset.pending[0].why, "totals");
});

test("a tenant policy can tighten the mode, and the pane then runs in that mode", async () => {
  const { effectiveMode } = await import("../src/core/policy.js");
  const capped = effectiveMode({ tenantPolicy: { maxMode: "review" }, requested: "yolo" });
  assert.equal(capped, "review", "the ceiling wins over the request");
  // And that is the mode the runner is built with, so the write waits for the person.
  const { changeset, run } = runner("excel", capped);
  await run("excel.write_range", { address: "A1", values: [[1]] });
  assert.equal(changeset.pending.length, 1);
});

test("a write larger than the deployment allows is refused whole, with the number", async () => {
  const adapter = host("excel");
  const runnerWithLimit = createActionRunner({
    adapter,
    changeset: new Changeset(),
    mode: "yolo",
    tenantPolicy: { maxCellsPerWrite: 2 },
  });
  await assert.rejects(() => runnerWithLimit.run("excel.write_range", { address: "A1", values: [[1, 2, 3]] }), /would write 3 cells; the limit here is 2/);
  assert.equal(adapter.executed.length, 0);
});

test("a change the host refuses comes back as a refusal, not as an applied change", async () => {
  const { changeset, run } = runner("excel", "yolo", { fail: { code: CODES.READ_ONLY, message: "the file is read-only" } });
  await assert.rejects(() => run("excel.write_range", { address: "A1", values: [[1]] }), /the file is read-only/);
  assert.equal(changeset.applied.length, 0);
  assert.equal(changeset.failed.length, 1);
});
