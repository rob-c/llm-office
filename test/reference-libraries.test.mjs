// The two libraries the model reads from: the Office.js reference it consults before inventing an
// API, and the skills it can load as playbooks.
//
// Both are data, and data drifts. The reference must document real signatures for real hosts, and
// a skill must only point at verbs that exist — because a playbook that calls `excel.create_pivot`
// when the catalogue has no such verb is worse than no playbook at all. One test per entry, so a
// single bad row names itself.

import assert from "node:assert/strict";
import test from "node:test";
import { formatMatches, loadApiIndex, searchApi } from "../src/core/apiIndex.js";
import { VERBS } from "../src/core/catalogue.js";
import { suggestSkills } from "../src/core/skillsRouter.js";
import { inlineSkills } from "../scripts/build.mjs";

const INDEX = loadApiIndex().entries;
const SKILLS = inlineSkills();
const VERB_NAMES = new Set(Object.keys(VERBS));
const HOSTS = ["Excel", "Word", "PowerPoint"];

// ─────────────────────────────────────────────────────── the Office.js reference, entry by entry

for (const entry of INDEX) {
  test(`${entry.name} is documented for ${entry.host}, with a signature and a reason to read it`, () => {
    assert.ok(HOSTS.includes(entry.host), `host ${entry.host}`);
    assert.match(entry.name, /^[A-Za-z][\w.]*$/, "an API name, dotted");
    assert.ok(entry.name.startsWith(`${entry.host}.`) || entry.name.includes("."), `${entry.name} should name its object`);
    assert.ok(entry.signature.length > 5, `${entry.name} has no signature`);
    assert.match(entry.since, /^\d+\.\d+$/, `${entry.name} has no requirement-set version`);
    assert.ok(entry.note.length > 20, `${entry.name} is not explained`);
  });
}

test("every host the pane runs in has something in the reference", () => {
  for (const host of HOSTS) assert.ok(INDEX.some((e) => e.host === host), host);
});

test("the reference's own note says what it is and is not", () => {
  const note = loadApiIndex().note;
  assert.match(note, /Curated/i);
  assert.match(note, /not exhaustive|Deliberately/i);
});

test("the reference is reachable through the search the model is given", () => {
  for (const entry of INDEX.slice(0, 8)) {
    const found = searchApi(entry.name, { limit: 1 });
    assert.equal(found.matches[0]?.name, entry.name, entry.name);
  }
});

test("an entry's search result is the three lines the model reads", () => {
  const [entry] = INDEX;
  const text = formatMatches(searchApi(entry.name, { limit: 1 }));
  assert.ok(text.includes(entry.signature));
  assert.ok(text.includes(entry.note));
});

test("no two entries document the same name in the same host", () => {
  const keys = INDEX.map((e) => `${e.host}/${e.name}`);
  assert.equal(new Set(keys).size, keys.length);
});

test("the documented versions are requirement-set versions, not dates", () => {
  for (const entry of INDEX) assert.ok(!/^\d{4}-/.test(entry.since), entry.name);
});

// ─────────────────────────────────────────────────────── the skills, one by one

for (const skill of SKILLS) {
  test(`skill ${skill.name}: hosted, described, keyworded, and pointed at real verbs`, () => {
    assert.match(skill.name, /^(excel|word|ppt|outlook)-[a-z0-9-]+$/, "a host-prefixed slug");
    assert.ok(skill.hosts.length >= 1, "it must say which apps it is for");
    for (const host of skill.hosts) assert.ok(["excel", "word", "powerpoint", "outlook"].includes(host), host);
    assert.ok(skill.description.length >= 20, "a one-line description");
    assert.ok(skill.keywords.length >= 3, "keywords are what routing matches on");
    assert.ok(skill.triggers.length >= 1, "a quoted phrase from its 'Use this when' line");
    assert.ok(skill.body.length > 200, "a body worth loading");

    const referenced = [...skill.body.matchAll(/`((?:excel|word|ppt|outlook|meta)\.[a-z0-9_]+)`/g)].map((m) => m[1]);
    assert.ok(referenced.length >= 1, "a playbook should name the verbs it uses");
    for (const verb of referenced) assert.ok(VERB_NAMES.has(verb), `${skill.name} references unknown verb ${verb}`);
  });
}

test("no two skills share a name", () => {
  assert.equal(new Set(SKILLS.map((s) => s.name)).size, SKILLS.length);
});

test("the skill names' host prefixes agree with the hosts they declare", () => {
  for (const skill of SKILLS) {
    const prefix = skill.name.split("-")[0];
    const expected = prefix === "ppt" ? "powerpoint" : prefix;
    assert.ok(skill.hosts.includes(expected), `${skill.name} declares ${skill.hosts.join(",")}`);
  }
});

test("every host has skills of its own", () => {
  for (const host of ["excel", "word", "powerpoint", "outlook"]) {
    assert.ok(SKILLS.some((s) => s.hosts.includes(host)), host);
  }
});

test("a skill routes to itself when asked with its own keywords", () => {
  for (const skill of SKILLS) {
    const request = skill.keywords.slice(0, 3).join(" ");
    const found = suggestSkills({ request, host: skill.hosts[0], skills: SKILLS, limit: 3 });
    assert.ok(found.some((match) => match.name === skill.name), `${skill.name} did not find itself for “${request}”`);
  }
});

test("each skill's triggers are short phrases, not whole paragraphs", () => {
  for (const skill of SKILLS) {
    for (const trigger of skill.triggers) {
      assert.equal(trigger.includes("\n"), false, `${skill.name}: a trigger must be one phrase`);
      assert.ok(trigger.length >= 3 && trigger.length <= 200, `${skill.name}: “${trigger}” is ${trigger.length} characters`);
    }
  }
});

test("a skill's version is a date or a schema version, so a stale one can be spotted", () => {
  for (const skill of SKILLS) {
    assert.match(String(skill.version), /^\d+(\.\d+)*$|^\d{4}-\d{2}-\d{2}$/, `${skill.name}: ${skill.version}`);
  }
});
