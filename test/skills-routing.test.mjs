// Which skill is worth offering for this request, and the meta-tools that serve them.
//
// Deliberately dumb and explainable — no embeddings, no network — but measured: the
// vocabulary comes from the skills themselves, so an author tunes routing in the SKILL.md
// rather than here. That means these tests are about behaviour a skill author relies on:
// a keyword beats a name, a word that names a part of every document qualifies nothing,
// and another host's skill is never offered.

import assert from "node:assert/strict";
import test from "node:test";
import { inlineSkills } from "../scripts/build.mjs";
import { readAsset } from "../src/core/assets.js";
import { VERBS } from "../src/core/catalogue.js";
import { expandSlashInput, slashCommandsFor } from "../src/core/next-query.js";
import { buildSystemPrompt } from "../src/core/prompt.js";
import { SKILL_TOOLS, createSkillTools } from "../src/core/skillTools.js";
import { selectAutoSkill, stem, suggestSkills, triggersOf } from "../src/core/skillsRouter.js";

const SKILLS = [
  {
    name: "excel-formula-debug",
    description: "Trace formula errors and fix broken references",
    hosts: ["excel"],
    keywords: ["#N/A", "broken formula", "formula error"],
  },
  {
    name: "word-redline-summary",
    description: "Summarise tracked changes and comments",
    hosts: ["word"],
    keywords: ["tracked changes", "redline"],
  },
  {
    name: "ppt-speaker-notes",
    description: "Write presenter notes for slides",
    hosts: ["powerpoint"],
    keywords: ["speaker notes"],
  },
];

// ─────────────────────────────────────────────────────── stemming

const STEMS = [
  ["errors", "error"],
  ["studies", "study"],
  ["running", "runn"],
  ["cleaner", "clean"],
  ["boxes", "box"],
  ["cats", "cat"],
  ["class", "class"],
  ["makers", "maker"],
  ["user's", "user"],
  ["data", "data"],
];
for (const [word, stemmed] of STEMS) {
  test(`stem("${word}") is "${stemmed}"`, () => {
    assert.equal(stem(word), stemmed);
  });
}

test("stemming makes two forms of the same word match", () => {
  assert.equal(stem("formulas"), stem("formula"));
  assert.equal(stem("slides"), stem("slide"));
});

// ─────────────────────────────────────────────────────── triggers in a skill body

test("the quoted phrases of a 'Use this when' line are the triggers", () => {
  assert.deepEqual(triggersOf('Use this when the user says "fix my formula" or "why is this #N/A".'), [
    "fix my formula",
    "why is this #N/A",
  ]);
});

test("a body with no such line has no triggers", () => {
  assert.deepEqual(triggersOf("# Title\n\nSome instructions."), []);
  assert.deepEqual(triggersOf(null), []);
});

// ─────────────────────────────────────────────────────── routing

test("a keyword in the request is the strongest signal", () => {
  const [match] = suggestSkills({ request: "my formula shows #N/A, fix it", host: "excel", skills: SKILLS });
  assert.equal(match.name, "excel-formula-debug");
  assert.match(match.reason, /matches #N\/A/);
});

test("a phrase keyword outweighs a single word", () => {
  const phrase = suggestSkills({ request: "add speaker notes", host: "powerpoint", skills: SKILLS })[0];
  assert.equal(phrase.name, "ppt-speaker-notes");
});

test("a word that names a part of every document qualifies nothing on its own", () => {
  assert.deepEqual(suggestSkills({ request: "move the box to the left", host: "excel", skills: SKILLS }), []);
});

test("another host's skill is never offered", () => {
  assert.deepEqual(suggestSkills({ request: "summarise tracked changes", host: "excel", skills: SKILLS }), []);
});

test("a skill with no host restriction may be offered anywhere", () => {
  const universal = [{ name: "tidy-table", description: "Tidy a table of data", keywords: ["tidy table"] }];
  assert.equal(suggestSkills({ request: "tidy table please", host: "word", skills: universal }).length, 1);
});

test("one shared word in the description is an echo, not a reason", () => {
  const skills = [{ name: "zzz", description: "Formula things", keywords: [] }];
  assert.deepEqual(suggestSkills({ request: "formula", host: "excel", skills }), []);
});

test("two shared words in the description are enough for a skill with no keywords", () => {
  const skills = [{ name: "zzz", description: "Summarise comments and revisions", keywords: [] }];
  assert.equal(suggestSkills({ request: "summarise the comments and revisions", host: "word", skills }).length, 1);
});

test("an empty or meaningless request suggests nothing", () => {
  assert.deepEqual(suggestSkills({ request: "", skills: SKILLS }), []);
  assert.deepEqual(suggestSkills({ request: "the and of to", skills: SKILLS }), []);
});

test("the limit caps how many skills are offered", () => {
  const many = Array.from({ length: 5 }, (_, i) => ({
    name: `excel-skill-${i}`,
    description: "formula errors",
    keywords: ["#N/A"],
  }));
  assert.equal(suggestSkills({ request: "#N/A", host: "excel", skills: many, limit: 2 }).length, 2);
});

test("a skill whose host matches the open pane scores higher than one that does not", () => {
  const skills = [
    { name: "excel-alpha", description: "x", keywords: ["#N/A"], hosts: ["excel"] },
    { name: "excel-beta", description: "x", keywords: ["#N/A"] },
  ];
  const [first] = suggestSkills({ request: "#N/A", host: "excel", skills });
  assert.equal(first.name, "excel-alpha");
});

test("every suggestion carries a reason a person could read", () => {
  const [match] = suggestSkills({ request: "a broken formula", host: "excel", skills: SKILLS });
  assert.match(match.reason, /^matches /);
});

// ─────────────────────────────────────────────────────── the meta-tools

const tools = createSkillTools({
  host: "excel",
  skills: () => SKILLS,
  load: async (name) => `# ${name}\ninstructions`,
});

test("the three skill tools are the ones it handles", () => {
  for (const name of SKILL_TOOLS) assert.equal(tools.handles(name), true, name);
  assert.equal(tools.handles("excel.read_range"), false);
});

test("listing says what is installed, by name and one line", async () => {
  const listed = await tools.run("meta.skills_list");
  assert.equal(listed.skills.length, 3);
  assert.deepEqual(Object.keys(listed.skills[0]).sort(), ["description", "name"]);
});

test("loading a skill by its exact name returns its body", async () => {
  const loaded = await tools.run("meta.skills_load", { name: "excel-formula-debug" });
  assert.equal(loaded.body, "# excel-formula-debug\ninstructions");
});

test("a name with spaces for hyphens, in any case, is the same skill", async () => {
  const loaded = await tools.run("meta.skills_load", { name: "Excel Formula Debug" });
  assert.equal(loaded.name, "excel-formula-debug");
});

test("short host-stripped slugs and leading slashes resolve cleanly", async () => {
  const bySlug = await tools.run("meta.skills_load", { name: "formula-debug" });
  assert.equal(bySlug.name, "excel-formula-debug");
  const bySlash = await tools.run("meta.skills_load", { name: "/redline-summary" });
  assert.equal(bySlash.name, "word-redline-summary");
});

test("a name that does not exist is refused, and the list is the repair", async () => {
  await assert.rejects(() => tools.run("meta.skills_load", { name: "model-audit" }), (err) => {
    assert.equal(err.code, "INVALID_ARGUMENT");
    assert.match(err.message, /installed here: excel-formula-debug, word-redline-summary, ppt-speaker-notes/);
    return true;
  });
});

test("suggesting with no fit says to do the work directly rather than leaving it blank", async () => {
  const suggested = await tools.run("meta.skills_suggest", { request: "qqqq" });
  assert.deepEqual(suggested.suggestions, []);
  assert.match(suggested.note, /do it directly with the document's own tools/);
});

test("suggesting a real request returns the matches with their reasons", async () => {
  const suggested = await tools.run("meta.skills_suggest", { request: "fix the formula error" });
  assert.equal(suggested.suggestions[0].name, "excel-formula-debug");
  assert.ok(suggested.suggestions[0].reason);
});

test("a suggestion can name the host it is asking about", async () => {
  const suggested = await tools.run("meta.skills_suggest", { request: "tracked changes", host: "word" });
  assert.equal(suggested.suggestions[0].name, "word-redline-summary");
});

test("a tool that is not a skill tool is refused as unsupported", async () => {
  await assert.rejects(() => tools.run("meta.lookup_api", { query: "x" }), /is not a skill tool/);
});

// ─────────────────────────────────────────────────────── reading an asset

test("an asset is read from the add-in's own origin when there is one", async () => {
  const text = await readAsset(new URL("http://127.0.0.1:3000/strings/en-GB.json"), {
    fetchImpl: async () => ({ ok: true, status: 200, text: async () => '{"hello":"hi"}' }),
  });
  assert.equal(text, '{"hello":"hi"}');
});

test("a missing asset is an error naming the file and the status", async () => {
  await assert.rejects(
    () => readAsset(new URL("http://127.0.0.1:3000/b.json"), { fetchImpl: async () => ({ ok: false, status: 404 }) }),
    /could not load \/b\.json \(404\)/,
  );
});

// ─────────────────────────────────────────────────────── bundled skill quality & routing corpus

test("all 31 bundled skills have valid metadata, triggers, and only reference real catalogue verbs", () => {
  const skills = inlineSkills();
  const verbNames = new Set(Object.keys(VERBS));
  assert.equal(skills.length, 31);
  for (const skill of skills) {
    assert.ok(Array.isArray(skill.hosts) && skill.hosts.length >= 1, `${skill.name}: missing hosts`);
    assert.ok(skill.description.length >= 20, `${skill.name}: description too short`);
    assert.ok(skill.keywords.length >= 4, `${skill.name}: expected >= 4 keywords, got ${skill.keywords.length}`);
    assert.ok(skill.triggers.length >= 1, `${skill.name}: expected >= 1 parsed trigger`);
    for (const trigger of skill.triggers) {
      assert.equal(/\r|\n/.test(trigger), false, `${skill.name}: trigger contains raw newline: ${JSON.stringify(trigger)}`);
    }
    const refs = [...skill.body.matchAll(/`((?:excel|word|ppt|outlook|meta)\.[a-z0-9_]+)`/g)].map((m) => m[1]);
    assert.ok(refs.length >= 2, `${skill.name}: expected skill to guide concrete catalogue verbs`);
    for (const ref of refs) {
      assert.ok(verbNames.has(ref), `${skill.name}: references unknown verb ${ref}`);
    }
  }
});

test("bundled 31-skill routing corpus maps realistic requests to the right top-1 skill across all four hosts", () => {
  const skills = inlineSkills();
  const corpus = [
    ["excel", "reconcile actuals vs budget and explain the variance", "excel-variance-reconcile"],
    ["excel", "get this workbook ready for print and PDF export", "excel-publish-prep"],
    ["excel", "audit this financial model for formula errors and circular refs", "excel-model-audit"],
    ["excel", "clean up duplicates and trailing spaces in this CSV table", "excel-data-cleanup"],
    ["excel", "build a KPI executive dashboard with charts", "excel-dashboard-builder"],
    ["excel", "profile this dataset for outliers and missing values", "excel-data-profiler"],
    ["excel", "why is B12 returning #REF! and #VALUE!", "excel-formula-debug"],
    ["excel", "compare base upside and downside scenarios", "excel-scenario"],
    ["excel", "build a two-way sensitivity table for discount rate vs growth", "excel-sensitivity-table"],
    ["excel", "turn this spreadsheet summary into a Word report", "excel-to-word-report"],
    ["excel", "build a pivot table summarizing revenue by region with slicers", "excel-pivot-studio"],
    ["excel", "review all open workbook comments and answer reviewer questions", "excel-comment-review"],
    ["word", "fill the {{client_name}} placeholders in this contract template", "word-template-fill"],
    ["word", "turn this long report into a one-page executive brief", "word-executive-brief"],
    ["word", "summarize all the tracked changes and reviewer comments", "word-redline-summary"],
    ["word", "rewrite this policy in plain English without jargon", "word-plain-english"],
    ["word", "polish this dissertation manuscript for journal submission", "word-academic-polish"],
    ["word", "fix margins, running headers and footers, and page numbers for PDF layout", "word-layout-polish"],
    ["word", "triage and resolve open word comments and reply to comments", "word-comment-triage"],
    ["powerpoint", "add a 4-step process flow diagram and timeline slide", "ppt-diagram-builder"],
    ["powerpoint", "fix overlapping shapes and align everything across the deck", "ppt-visual-polish"],
    ["powerpoint", "write speaker notes with timing cues for a 15-minute talk", "ppt-speaker-notes"],
    ["powerpoint", "create a 10-slide pitch deck outline for our board review", "ppt-deck-outline"],
    ["powerpoint", "rebrand this deck with our brand colors and standardize fonts", "ppt-brand-restyle"],
    ["powerpoint", "condense this 30-slide deck to 10 slides and move detail to appendix", "ppt-slide-surgery"],
    ["outlook", "prep a meeting brief and agenda for tomorrow review", "outlook-meeting-prep"],
    ["outlook", "triage this long email thread and list action items", "outlook-triage"],
    ["outlook", "draft a polite reply to this customer email", "outlook-reply"],
    ["outlook", "polish this email draft and make it more concise", "outlook-polish"],
    ["outlook", "schedule a follow-up meeting invite with the team", "outlook-schedule"],
    ["outlook", "write a polite follow-up nudge to chase unanswered items we are waiting on", "outlook-followup-radar"],
  ];
  for (const [host, request, expected] of corpus) {
    const matches = suggestSkills({ request, host, skills, limit: 3 });
    assert.equal(
      matches[0]?.name,
      expected,
      `host=${host} request=${JSON.stringify(request)} expected=${expected} got=${JSON.stringify(matches.map((m) => [m.name, m.score]))}`,
    );
  }
});

test("selectAutoSkill pre-loads high-confidence skills and leaves generic edits untouched", () => {
  const skills = inlineSkills();
  const hit = selectAutoSkill({
    request: "build a pivot table summarizing revenue by region with slicers",
    host: "excel",
    skills,
  });
  assert.equal(hit.activeSkill?.name, "excel-pivot-studio");
  assert.ok(hit.activeSkill.body.includes("excel.create_pivot"));

  for (const [host, request] of [
    ["excel", "bold cell B2"],
    ["word", "delete the last sentence"],
    ["powerpoint", "move slide 4 to the end"],
    ["outlook", "what time is this meeting"],
  ]) {
    const generic = selectAutoSkill({ request, host, skills });
    assert.equal(generic.activeSkill, null, `expected no auto-load for ${host}: ${request}`);
  }

  const prompt = buildSystemPrompt({ host: "excel", mode: "review", skills, activeSkill: hit.activeSkill });
  assert.match(prompt, /ACTIVE SKILL PLAYBOOK \(excel-pivot-studio\)/);
  assert.match(prompt, /excel\.create_pivot/);
});

test("expandSlashInput expands bare commands and slash commands with trailing arguments", () => {
  const skills = inlineSkills().filter((s) => s.hosts.includes("excel"));
  const cmds = slashCommandsFor("excel", skills, [
    { command: "/house-style", title: "House Style", prompt: "Apply corporate fonts and colors.", hosts: ["excel"] },
  ]);
  const bare = expandSlashInput("/pivot", cmds);
  assert.equal(bare.matched, true);
  assert.equal(bare.skillName, "excel-pivot-studio");
  assert.equal(bare.args, "");

  const withArgs = expandSlashInput("/reconcile Q1 Actuals vs Budget on Summary tab", cmds);
  assert.equal(withArgs.matched, true);
  assert.equal(withArgs.skillName, "excel-variance-reconcile");
  assert.match(withArgs.prompt, /User details: Q1 Actuals vs Budget on Summary tab/);

  const customWithArgs = expandSlashInput("/house-style Sheet2 only", cmds);
  assert.equal(customWithArgs.matched, true);
  assert.equal(customWithArgs.skillName, null);
  assert.match(customWithArgs.prompt, /Apply corporate fonts and colors\./);
  assert.match(customWithArgs.prompt, /Sheet2 only/);

  const plain = expandSlashInput("hello world", cmds);
  assert.equal(plain.matched, false);
  assert.equal(plain.prompt, "hello world");
});
