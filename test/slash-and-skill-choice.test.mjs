// Slash commands and the auto-selected skill: the two ways a person's shorthand becomes a
// playbook the model follows.
//
// `/debug B12 shows #N/A` has to mean the same thing as `/debug` plus a note, and a request that
// matches one skill clearly should load it on the first turn rather than costing a round trip. The
// rules are small and worth pinning exactly, because both are evaluated on every keystroke.

import assert from "node:assert/strict";
import test from "node:test";
import { expandSlashInput, slashCommandsFor } from "../src/core/next-query.js";
import { selectAutoSkill, suggestSkills } from "../src/core/skillsRouter.js";

const COMMANDS = slashCommandsFor("excel", [
  { name: "excel-formula-debug", description: "Trace formula errors" },
  { name: "excel-pivot-studio", description: "Build a pivot table" },
]);

// ─────────────────────────────────────────────────────── expanding a slash command

test("a bare command expands to the prompt that loads its skill", () => {
  const expanded = expandSlashInput("/debug", COMMANDS);
  assert.equal(expanded.matched, true);
  assert.equal(expanded.skillName, "excel-formula-debug");
  assert.equal(expanded.prompt, "Load and follow the excel-formula-debug skill for this document.");
  assert.equal(expanded.args, "");
});

test("arguments after the command are kept, and appended as the user's details", () => {
  const expanded = expandSlashInput("/debug B12 shows #N/A", COMMANDS);
  assert.equal(expanded.args, "B12 shows #N/A");
  assert.match(expanded.prompt, /^Load and follow the excel-formula-debug skill for this document\.\n\nUser details: B12 shows #N\/A$/);
});

test("the command is matched whatever its case", () => {
  assert.equal(expandSlashInput("/DEBUG", COMMANDS).matched, true);
});

test("leading and trailing whitespace is ignored", () => {
  assert.equal(expandSlashInput("   /debug   ", COMMANDS).args, "");
});

test("a command nobody knows is left as the text the person typed", () => {
  const expanded = expandSlashInput("/nope", COMMANDS);
  assert.equal(expanded.matched, false);
  assert.equal(expanded.prompt, "/nope");
});

test("plain text is not a command at all", () => {
  const expanded = expandSlashInput("summarise this sheet", COMMANDS);
  assert.equal(expanded.matched, false);
  assert.equal(expanded.skillName, null);
  assert.equal(expanded.prompt, "summarise this sheet");
});

test("a slash in the middle of a sentence is not a command", () => {
  assert.equal(expandSlashInput("compare A/B", COMMANDS).matched, false);
});

test("no input, and no commands, are both handled without throwing", () => {
  assert.deepEqual(expandSlashInput("", COMMANDS), { matched: false, command: null, skillName: null, prompt: "", args: "" });
  assert.equal(expandSlashInput("/debug", []).matched, false);
  assert.equal(expandSlashInput(null, null).matched, false);
});

test("a built-in command with no skill behind it still expands, with no skill name", () => {
  const word = slashCommandsFor("word", []);
  const expanded = expandSlashInput("/doc-audit", word);
  assert.equal(expanded.matched, true);
  assert.equal(expanded.skillName, null);
  assert.match(expanded.prompt, /word\.document_audit/);
});

// ─────────────────────────────────────────────────────── choosing a skill automatically

const SKILLS = [
  {
    name: "excel-pivot-studio",
    description: "Build and reshape pivot tables",
    hosts: ["excel"],
    keywords: ["pivot table", "slicer"],
    triggers: ["build a pivot table"],
    body: "# Pivot studio\nUse excel.create_pivot.",
  },
  {
    name: "excel-model-audit",
    description: "Audit a financial model for errors",
    hosts: ["excel"],
    keywords: ["model audit", "circular ref"],
    triggers: [],
    body: "# Model audit\nUse excel.find_errors.",
  },
  {
    name: "word-redline-summary",
    description: "Summarise tracked changes",
    hosts: ["word"],
    keywords: ["tracked changes"],
    body: "# Redlines",
  },
];

test("a clear match loads the skill, so the first turn already follows the playbook", () => {
  const chosen = selectAutoSkill({ request: "build a pivot table with slicers", host: "excel", skills: SKILLS });
  assert.equal(chosen.activeSkill.name, "excel-pivot-studio");
  assert.match(chosen.activeSkill.body, /excel\.create_pivot/);
  assert.deepEqual(chosen.recommended, []);
});

test("the loaded skill says how sure the match was, and why", () => {
  const chosen = selectAutoSkill({ request: "build a pivot table with slicers", host: "excel", skills: SKILLS });
  assert.ok(chosen.activeSkill.score >= 8);
  assert.match(chosen.activeSkill.reason, /^matches /);
});

test("a request that matches nothing loads nothing, and recommends nothing", () => {
  assert.deepEqual(selectAutoSkill({ request: "say hello", host: "excel", skills: SKILLS }), { activeSkill: null, recommended: [] });
});

test("a moderate match is recommended rather than loaded, so the model decides", () => {
  const chosen = selectAutoSkill({ request: "pivot", host: "excel", skills: SKILLS });
  assert.equal(chosen.activeSkill, null);
  assert.ok(chosen.recommended.length >= 1);
  assert.equal(chosen.recommended[0].name, "excel-pivot-studio");
});

test("a keyword phrase is a strong enough match to load on its own", () => {
  const chosen = selectAutoSkill({ request: "pivot table", host: "excel", skills: SKILLS });
  assert.equal(chosen.activeSkill.name, "excel-pivot-studio");
});

test("two skills that are close together are recommended, not guessed between", () => {
  const twins = [
    { ...SKILLS[0], name: "excel-pivot-one", keywords: ["pivot table"] },
    { ...SKILLS[0], name: "excel-pivot-two", keywords: ["pivot table"] },
  ];
  const chosen = selectAutoSkill({ request: "build a pivot table", host: "excel", skills: twins });
  assert.equal(chosen.activeSkill, null);
  assert.equal(chosen.recommended.length, 2);
});

test("a skill with no body cannot be loaded, so it is only recommended", () => {
  const bodiless = [{ ...SKILLS[0], body: "" }];
  const chosen = selectAutoSkill({ request: "build a pivot table with slicers", host: "excel", skills: bodiless });
  assert.equal(chosen.activeSkill, null);
  assert.equal(chosen.recommended[0].name, "excel-pivot-studio");
});

test("another host's skill is never chosen", () => {
  const chosen = selectAutoSkill({ request: "summarise tracked changes", host: "excel", skills: SKILLS });
  assert.deepEqual(chosen, { activeSkill: null, recommended: [] });
});

test("an empty request chooses nothing", () => {
  assert.deepEqual(selectAutoSkill({ request: "", host: "excel", skills: SKILLS }), { activeSkill: null, recommended: [] });
});

test("what is loaded is the skill's own words, not a summary of them", () => {
  const chosen = selectAutoSkill({ request: "build a pivot table with slicers", host: "excel", skills: SKILLS });
  const skill = SKILLS.find((s) => s.name === chosen.activeSkill.name);
  assert.equal(chosen.activeSkill.body, skill.body);
  assert.equal(chosen.activeSkill.description, skill.description);
});

test("the auto-selection agrees with the recommendation list it is built on", () => {
  const request = "build a pivot table with slicers";
  const ranked = suggestSkills({ request, host: "excel", skills: SKILLS, limit: 2 });
  const chosen = selectAutoSkill({ request, host: "excel", skills: SKILLS });
  assert.equal(chosen.activeSkill.name, ranked[0].name);
});
