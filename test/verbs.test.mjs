// The action catalogue is the single source of truth for the tool list, the risk class the
// policy engine uses, the string the review card shows, and the annotations an MCP client
// reads. These tests are invariants over every verb rather than examples of a few, because
// the failure mode is a verb that arrives without one of those four things.

import assert from "node:assert/strict";
import test from "node:test";
import { VERB_NAMES, VERBS, isRead, readsDocumentContent, toolDefinitions, verbsFor } from "../src/core/catalogue.js";
import {
  MAX_WIDTH_HINT,
  RISK,
  annotations,
  describeVerb,
  hostKind,
  verbNames,
} from "../src/core/verbs.js";

const RISKS = Object.values(RISK);

// ─────────────────────────────────────────────────────── shape of the catalogue

test("the catalogue has every host's verbs and the meta-tools", () => {
  assert.ok(VERB_NAMES.length > 100, `only ${VERB_NAMES.length} verbs`);
  for (const host of ["excel.", "word.", "ppt.", "meta."]) {
    assert.ok(VERB_NAMES.some((name) => name.startsWith(host)), host);
  }
});

test("every verb is registered under the name it is keyed by", () => {
  for (const [key, entry] of Object.entries(VERBS)) {
    assert.equal(entry.name, key, key);
  }
});

test("every verb name begins with its own host", () => {
  for (const [key, entry] of Object.entries(VERBS)) {
    assert.ok(key.startsWith(`${entry.host}.`), `${key} vs host ${entry.host}`);
  }
});

test("every verb has a risk class the policy engine knows", () => {
  for (const [key, entry] of Object.entries(VERBS)) {
    assert.ok(RISKS.includes(entry.risk), `${key} has risk ${entry.risk}`);
  }
});

test("every verb has a description, because that is what the model reads", () => {
  for (const [key, entry] of Object.entries(VERBS)) {
    assert.equal(typeof entry.description, "string", key);
    assert.ok(entry.description.length > 10, `${key} describes itself in ${entry.description?.length} characters`);
  }
});

test("every verb can be previewed, because that is what the person approves", () => {
  for (const [key, entry] of Object.entries(VERBS)) {
    assert.equal(typeof entry.preview, "function", key);
    assert.equal(typeof entry.preview({}), "string", `${key} preview`);
  }
});

test("the meta-tools come last, so the document verbs lead the list", () => {
  const names = verbNames();
  const firstMeta = names.findIndex((n) => VERBS[n].host === "meta");
  assert.ok(firstMeta > 0);
  assert.ok(names.slice(firstMeta).every((n) => VERBS[n].host === "meta"));
});

test("PowerPoint is named two ways and both work", () => {
  assert.equal(hostKind("ppt"), "powerpoint");
  assert.equal(hostKind("excel"), "excel");
  assert.deepEqual(verbsFor("ppt"), verbsFor("powerpoint"));
  assert.ok(verbsFor("powerpoint").length > 10);
});

test("a verb's description can be read back, and an unknown verb has none", () => {
  assert.ok(describeVerb("excel.read_range").length > 10);
  assert.equal(describeVerb("excel.teleport"), "");
});

// ─────────────────────────────────────────────────────── the tool list

test("the tool list is in OpenAI function format", () => {
  for (const definition of toolDefinitions({})) {
    assert.equal(definition.type, "function");
    assert.equal(typeof definition.function.name, "string");
    assert.equal(definition.function.parameters.type, "object");
  }
});

test("the escape hatch is not offered unless the user turned it on", () => {
  assert.equal(toolDefinitions({}).some((d) => d.function.name === "meta.execute_officejs"), false);
  assert.equal(toolDefinitions({ allowExecuteJs: true }).some((d) => d.function.name === "meta.execute_officejs"), true);
});

test("a supported list limits the host verbs, and never the meta-tools", () => {
  const names = toolDefinitions({ supported: ["excel.read_range"] }).map((d) => d.function.name);
  assert.ok(names.includes("excel.read_range"));
  assert.ok(!names.includes("excel.write_range"));
  assert.ok(names.includes("meta.skills_list"));
});

test("default supported (null) offers every non-gated verb, while explicit supported: [] offers only meta tools", () => {
  assert.equal(toolDefinitions({}).length, VERB_NAMES.length - 1); // minus the gated verb
  const none = toolDefinitions({ supported: [] });
  assert.ok(none.length > 0 && none.every((d) => d.function.name.startsWith("meta.")));
});

test("anything that changes the document is asked to say why", () => {
  for (const definition of toolDefinitions({})) {
    const entry = VERBS[definition.function.name];
    const mutates = entry.host !== "meta" && entry.risk !== RISK.READ;
    const hasWhy = "why" in definition.function.parameters.properties;
    assert.equal(hasWhy, mutates, definition.function.name);
  }
});

test("a read is never asked why: it changes nothing", () => {
  const read = toolDefinitions({}).find((d) => d.function.name === "excel.read_range");
  assert.equal("why" in read.function.parameters.properties, false);
});

test("the 'why' field asks for one short sentence", () => {
  const write = toolDefinitions({}).find((d) => d.function.name === "excel.write_range");
  assert.match(write.function.parameters.properties.why.description, /140 characters at most/);
});

test("required parameters survive the trip to the model", () => {
  const write = toolDefinitions({}).find((d) => d.function.name === "excel.write_range");
  assert.deepEqual(write.function.parameters.required, ["address", "values"]);
});

// ─────────────────────────────────────────────────────── MCP annotations

test("a read is annotated read-only and idempotent", () => {
  assert.deepEqual(annotations("excel.read_range"), {
    readOnlyHint: true,
    destructiveHint: false,
    idempotentHint: true,
    openWorldHint: false,
  });
});

test("an overwrite is annotated destructive, because it can replace content", () => {
  assert.equal(annotations("excel.write_range").destructiveHint, true);
});

test("a deletion is annotated destructive", () => {
  assert.equal(annotations("excel.clear_range").destructiveHint, true);
});

test("nothing in this catalogue is open-world: the pane talks to one server", () => {
  for (const name of VERB_NAMES) assert.equal(annotations(name).openWorldHint, false, name);
});

// ─────────────────────────────────────────────────────── reading the document

test("a document read is one thing and a meta-tool is another", () => {
  assert.equal(readsDocumentContent("excel.read_range"), true);
  assert.equal(readsDocumentContent("meta.lookup_api"), false);
  assert.equal(readsDocumentContent("meta.ask_person"), false);
});

test("a write is not a document read, however much it returns", () => {
  assert.equal(readsDocumentContent("excel.write_range"), false);
  assert.equal(isRead("excel.write_range"), false);
});

test("an unknown verb is neither", () => {
  assert.equal(readsDocumentContent("excel.teleport"), false);
  assert.equal(isRead("excel.teleport"), false);
});

test("isRead agrees with the risk class for every verb", () => {
  for (const name of VERB_NAMES) {
    assert.equal(isRead(name), VERBS[name].risk === RISK.READ, name);
  }
});

// ─────────────────────────────────────────────────────── the shared schema pieces

test("the width hint stays in step with the vision limit", async () => {
  const { MAX_IMAGE_WIDTH } = await import("../src/core/vision.js");
  assert.equal(MAX_WIDTH_HINT, MAX_IMAGE_WIDTH);
});

test("the preview text is clipped, so a long question cannot fill the card", () => {
  assert.match(VERBS["meta.ask_person"].preview({ question: "q".repeat(200) }), /…$/);
});

test("the escape hatch preview says how much code it would run", () => {
  assert.equal(VERBS["meta.execute_officejs"].preview({ code: "abcdef" }), "Run 6 characters of Office.js");
});
