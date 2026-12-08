// How a batch of proposed changes is presented: by count, not by hope.
//
// A turn can produce thirty-four actions. The rule in core/present.js is a pure decision
// — individual cards, then groups by target, then one summary — and it is the difference
// between a review a person can do and a wall of buttons they approve blind. The tests
// below pin the boundaries, because the boundaries are the product decision.

import assert from "node:assert/strict";
import test from "node:test";
import {
  GROUP_MAX,
  INDIVIDUAL_MAX,
  presentChanges,
  riskSummary,
  targetOf,
} from "../src/core/present.js";

const change = (over = {}) => ({ id: "c1", verb: "excel.write_range", args: { sheet: "Sheet1" }, preview: "Write B2", risk: "overwrite", ...over });

// ─────────────────────────────────────────────────────── targets

test("an Excel change targets the sheet it names", () => {
  assert.deepEqual(targetOf({ verb: "excel.write_range", args: { sheet: "Q1" } }), { key: "excel:q1", label: "Q1" });
});

test("an Excel change with no sheet targets the active sheet", () => {
  assert.deepEqual(targetOf({ verb: "excel.write_range", args: {} }), { key: "excel:active sheet", label: "active sheet" });
});

test("an Excel change that writes elsewhere targets the destination", () => {
  assert.equal(targetOf({ verb: "excel.copy_range", args: { dest_sheet: "Archive" } }).key, "excel:archive");
});

test("a PowerPoint change targets its slide, counted from one for the reader", () => {
  assert.deepEqual(targetOf({ verb: "ppt.add_shape", args: { slide: 2 } }), { key: "ppt:2", label: "Slide 3" });
});

test("a deck-wide PowerPoint change targets the deck", () => {
  assert.deepEqual(targetOf({ verb: "ppt.deck_audit", args: {} }), { key: "ppt:deck", label: "Deck" });
});

test("a PowerPoint change that names index instead of slide still finds the slide", () => {
  assert.equal(targetOf({ verb: "ppt.add_slide", args: { index: 0 } }).label, "Slide 1");
});

test("a Word change targets its paragraph, or the document", () => {
  assert.deepEqual(targetOf({ verb: "word.insert_paragraph", args: { index: 4 } }), { key: "word:4", label: "¶4" });
  assert.deepEqual(targetOf({ verb: "word.insert_toc", args: {} }), { key: "word:document", label: "Document" });
});

test("anything with no host is grouped as Other", () => {
  assert.deepEqual(targetOf({ verb: "meta.ask_person" }), { key: "other", label: "Other" });
  assert.deepEqual(targetOf({}), { key: "other", label: "Other" });
});

// ─────────────────────────────────────────────────────── risk summary

test("the risk summary names deletions first", () => {
  assert.equal(
    riskSummary([{ risk: "destructive" }, { risk: "overwrite" }, { risk: "overwrite" }, { risk: "additive" }]),
    " · 1 deletion · 2 overwrite",
  );
});

test("additive work is only worth naming when nothing else happens", () => {
  assert.equal(riskSummary([{ risk: "additive" }]), " · 1 additive");
  assert.equal(riskSummary([{ risk: "additive" }, { risk: "overwrite" }]), " · 1 overwrite");
});

test("structural changes are named as structural", () => {
  assert.equal(riskSummary([{ risk: "structural" }, { risk: "structural" }]), " · 2 structural");
});

test("a plural is a plural: two deletions are deletions", () => {
  assert.equal(riskSummary([{ risk: "destructive" }, { risk: "destructive" }]), " · 2 deletions");
});

test("nothing risky is an empty suffix, not a stray separator", () => {
  assert.equal(riskSummary([]), "");
  assert.equal(riskSummary([{ risk: "unknown" }]), "");
});

// ─────────────────────────────────────────────────────── the three presentations

test("no changes is its own mode, with a sentence a person reads", () => {
  assert.deepEqual(presentChanges([]), { mode: "empty", count: 0, groups: [], summary: "No changes." });
});

test("changes the user skipped do not count as changes", () => {
  assert.equal(presentChanges([change({ state: "skipped" })]).mode, "empty");
});

test(`up to ${INDIVIDUAL_MAX} changes are shown one card each`, () => {
  const changes = Array.from({ length: INDIVIDUAL_MAX }, (_, i) => change({ id: `c${i}`, preview: `p${i}` }));
  const out = presentChanges(changes);
  assert.equal(out.mode, "individual");
  assert.equal(out.groups.length, INDIVIDUAL_MAX);
  assert.deepEqual(out.groups.map((g) => g.key), changes.map((c) => c.id));
});

test(`past ${INDIVIDUAL_MAX} and up to ${GROUP_MAX} the changes are grouped by target`, () => {
  const changes = Array.from({ length: 8 }, (_, i) => change({ id: `c${i}`, args: { sheet: i < 6 ? "Sheet1" : "Sheet2" } }));
  const out = presentChanges(changes);
  assert.equal(out.mode, "grouped");
  assert.equal(out.groups.length, 2);
  assert.equal(out.groups[0].changes.length, 6);
});

test("a grouped summary says how many, in how many places, and what it costs", () => {
  const changes = Array.from({ length: 8 }, (_, i) => change({ id: `c${i}`, args: { sheet: "Sheet1" }, risk: "overwrite" }));
  assert.equal(presentChanges(changes).summary, "8 changes in 1 place · 8 overwrite");
});

test(`past ${GROUP_MAX} changes it is one bulk entry that expands`, () => {
  const changes = Array.from({ length: GROUP_MAX + 1 }, (_, i) => change({ id: `c${i}` }));
  const out = presentChanges(changes);
  assert.equal(out.mode, "bulk");
  assert.equal(out.groups.length, 1);
  assert.equal(out.groups[0].changes.length, GROUP_MAX + 1);
  assert.match(out.summary, new RegExp(`^Review ${GROUP_MAX + 1} changes`));
});

test("the boundaries can be moved by the caller, for a narrower pane", () => {
  const changes = Array.from({ length: 4 }, (_, i) => change({ id: `c${i}` }));
  assert.equal(presentChanges(changes, { individualMax: 2, groupMax: 10 }).mode, "grouped");
  assert.equal(presentChanges(changes, { individualMax: 2, groupMax: 3 }).mode, "bulk");
});

test("the count is the number of live changes, whatever the mode", () => {
  const changes = [change({ id: "a" }), change({ id: "b", state: "skipped" }), change({ id: "c" })];
  assert.equal(presentChanges(changes).count, 2);
});

test("a group keeps the label of the first change that landed there", () => {
  const changes = Array.from({ length: 6 }, (_, i) => change({ id: `c${i}`, args: { sheet: "Revenue" } }));
  assert.equal(presentChanges(changes).groups[0].label, "Revenue");
});

test("one change still gets a summary in the singular", () => {
  assert.equal(presentChanges([change()]).summary, "1 change to review");
});
