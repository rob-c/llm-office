// The shape of every tool the model is offered.
//
// A tool definition is a contract with a language model: a name, a description, a JSON-schema
// object and a list of required properties. If a property is not declared, the model cannot
// know what to put in it; if `required` names something that is not declared, a strict client
// refuses the whole tool. These are invariants over the catalogue rather than examples, because
// the failure mode is one verb arriving malformed among two hundred.

import assert from "node:assert/strict";
import test from "node:test";
import { VERB_NAMES, VERBS, toolDefinitions } from "../src/core/catalogue.js";
import { RISK } from "../src/core/verbs.js";

const TYPES = ["string", "integer", "number", "boolean", "array", "object"];

/** Parameters that declare no type. One is known; the test below keeps the list honest. */
const UNTYPED = new Set(["excel.conditional_format.value"]);

const definitions = toolDefinitions({ allowExecuteJs: true });
const byName = new Map(definitions.map((d) => [d.function.name, d]));

test("every verb in the catalogue is offered to the model, including the escape hatch", () => {
  assert.equal(definitions.length, VERB_NAMES.length);
});

const SCHEMA_KEYS = new Set(["type", "description", "enum", "items", "default", "minimum", "maximum", "properties", "required"]);

test("every parameter is a plain JSON-schema object, with no invented keys", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    for (const [parameter, spec] of Object.entries(verb.parameters ?? {})) {
      assert.equal(typeof spec, "object", `${name}.${parameter}`);
      for (const key of Object.keys(spec)) assert.ok(SCHEMA_KEYS.has(key), `${name}.${parameter} has a "${key}" key`);
    }
  }
});

test("a parameter's description, when it has one, is a sentence rather than a word", () => {
  let described = 0;
  for (const [name, verb] of Object.entries(VERBS)) {
    for (const [parameter, spec] of Object.entries(verb.parameters ?? {})) {
      if (spec.description === undefined) continue;
      described += 1;
      assert.equal(typeof spec.description, "string", `${name}.${parameter}`);
      assert.ok(spec.description.length > 3, `${name}.${parameter} describes itself in ${spec.description.length} characters`);
    }
  }
  assert.ok(described > 100, `only ${described} parameters describe themselves`);
});

test("every declared type is a JSON-schema type", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    for (const [parameter, spec] of Object.entries(verb.parameters ?? {})) {
      if (spec.type === undefined) continue;
      assert.ok(TYPES.includes(spec.type), `${name}.${parameter} is a ${spec.type}`);
    }
  }
});

test("the parameters that declare no type are exactly the ones we know about", () => {
  const untyped = [];
  for (const [name, verb] of Object.entries(VERBS)) {
    for (const [parameter, spec] of Object.entries(verb.parameters ?? {})) {
      if (spec.type === undefined) untyped.push(`${name}.${parameter}`);
    }
  }
  assert.deepEqual(untyped.sort(), [...UNTYPED].sort());
});

test("a required parameter is always a declared one", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    const declared = new Set(Object.keys(verb.parameters ?? {}));
    for (const required of verb.required ?? []) {
      assert.ok(declared.has(required), `${name} requires ${required}, which it does not declare`);
    }
  }
});

test("required and properties reach the model exactly as the catalogue declares them", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    const definition = byName.get(name);
    assert.deepEqual(definition.function.parameters.required, verb.required ?? [], name);
    for (const parameter of Object.keys(verb.parameters ?? {})) {
      assert.ok(parameter in definition.function.parameters.properties, `${name}.${parameter}`);
    }
  }
});

test("a mutating verb is offered one extra property: the reason", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    const definition = byName.get(name);
    const mutates = verb.host !== "meta" && verb.risk !== RISK.READ;
    assert.equal("why" in definition.function.parameters.properties, mutates, name);
    if (mutates) assert.equal(definition.function.parameters.properties.why.type, "string");
  }
});

test("the reason is never required: a model that cannot explain itself can still act", () => {
  for (const definition of definitions) {
    assert.equal(definition.function.parameters.required.includes("why"), false, definition.function.name);
  }
});

test("no verb takes an argument called why in its own right", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    assert.equal("why" in (verb.parameters ?? {}), false, `${name} declares its own why`);
  }
});

test("an array parameter says what its items are", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    for (const [parameter, spec] of Object.entries(verb.parameters ?? {})) {
      if (spec.type !== "array") continue;
      assert.equal(typeof spec.items, "object", `${name}.${parameter} has no items`);
    }
  }
});

test("an enumerated parameter lists values that are all strings", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    for (const [parameter, spec] of Object.entries(verb.parameters ?? {})) {
      if (!spec.enum) continue;
      assert.ok(Array.isArray(spec.enum) && spec.enum.length > 0, `${name}.${parameter}`);
      for (const value of spec.enum) assert.equal(typeof value, "string", `${name}.${parameter}`);
    }
  }
});

test("no verb declares a parameter twice by accident, in different spellings", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    const keys = Object.keys(verb.parameters ?? {}).map((k) => k.toLowerCase());
    assert.equal(new Set(keys).size, keys.length, `${name} has two parameters that differ only in case`);
  }
});

test("a verb's description is long enough to be useful and short enough to be read", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    assert.ok(verb.description.length >= 15, `${name} describes itself in ${verb.description.length} characters`);
    assert.ok(verb.description.length <= 900, `${name} describes itself in ${verb.description.length} characters`);
  }
});

test("a verb that cannot be undone says so, so the review card can warn", () => {
  const irreversible = VERB_NAMES.filter((name) => VERBS[name].reversible === false && VERBS[name].host !== "meta" && VERBS[name].risk !== RISK.READ);
  assert.ok(irreversible.length > 0);
  for (const name of irreversible) assert.equal(typeof VERBS[name].preview, "function", name);
});

test("the escape hatch is the one gated verb, and it is destructive and irreversible", () => {
  const gated = VERB_NAMES.filter((name) => VERBS[name].gated);
  assert.deepEqual(gated, ["meta.execute_officejs"]);
  assert.equal(VERBS["meta.execute_officejs"].risk, RISK.DESTRUCTIVE);
  assert.equal(VERBS["meta.execute_officejs"].reversible, false);
});

test("a verb that requires a requirement set says which one and which version", () => {
  for (const [name, verb] of Object.entries(VERBS)) {
    if (!verb.requires) continue;
    assert.equal(typeof verb.requires.set, "string", name);
    assert.match(String(verb.requires.version), /^\d+\.\d+$/, name);
  }
});

test("every host has verbs, and each one's tool name starts with its host", () => {
  for (const definition of definitions) {
    const entry = VERBS[definition.function.name];
    assert.ok(definition.function.name.startsWith(`${entry.host}.`), definition.function.name);
  }
});

test("a tool definition is JSON-serialisable, because it is sent as JSON", () => {
  for (const definition of definitions) {
    assert.doesNotThrow(() => JSON.stringify(definition), definition.function.name);
  }
});
