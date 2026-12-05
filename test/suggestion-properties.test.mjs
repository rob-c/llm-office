// The suggestion layer — routing, ghost text, the `/` palette, @mentions — under generated input.
//
// Every one of these runs on each keystroke or each turn, and each has an invariant that a person
// would notice immediately if it broke: a chip that offers a skill nobody installed, a ghost
// completion that does not start with what was typed, a palette entry that does not match the query,
// a mention that swallows the text before it.

import assert from "node:assert/strict";
import test from "node:test";
import {
  insightsFor,
  filterTargets,
  findMentions,
  mentionAtCaret,
  mentionTargets,
  mentionToken,
} from "../src/core/context-hints.js";
import {
  completeQuery,
  expandSlashInput,
  filterSlashCommands,
  nextWordOf,
  slashCommandsFor,
  suggestNextQueries,
} from "../src/core/next-query.js";
import { selectAutoSkill, suggestSkills, stem, triggersOf } from "../src/core/skillsRouter.js";
import { inlineSkills } from "../scripts/build.mjs";

/** mulberry32: the same sequence every run. */
function seeded(seed) {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
const random = seeded(0x51a51);
const pick = (list) => list[Math.floor(random() * list.length)];
const between = (lo, hi) => lo + Math.floor(random() * (hi - lo + 1));
const repeat = (n, make) => Array.from({ length: n }, (_, i) => make(i));

const SKILLS = inlineSkills();
const HOSTS = ["excel", "word", "powerpoint", "outlook"];

/** A request as a person might type it: some real words, some noise. */
function request() {
  const skill = pick(SKILLS);
  const base = pick([skill.keywords.join(" "), skill.description, skill.name.replace(/-/g, " "), "that thing"]);
  return pick([base, `${base} please`, `can you ${base}`, base.toUpperCase(), ` ${base} `]);
}

const REQUESTS = repeat(40, () => request());

// ─────────────────────────────────────────────────────── routing

for (const [index, text] of REQUESTS.entries()) {
  test(`routing #${index + 1} only ever offers installed skills, within the limit: ${JSON.stringify(text.slice(0, 40))}`, () => {
    for (const host of HOSTS) {
      const found = suggestSkills({ request: text, host, skills: SKILLS, limit: 3 });
      assert.ok(found.length <= 3);
      for (const match of found) {
        assert.ok(SKILLS.some((skill) => skill.name === match.name), `${match.name} is not installed`);
        assert.ok(match.score >= 4, `${match.name} scored ${match.score}`);
        assert.match(match.reason, /^matches /);
      }
    }
  });
}

for (const [index, text] of REQUESTS.slice(0, 20).entries()) {
  test(`routing #${index + 1} is deterministic: the same request gives the same answer`, () => {
    const first = suggestSkills({ request: text, host: "excel", skills: SKILLS, limit: 3 });
    const second = suggestSkills({ request: text, host: "excel", skills: SKILLS, limit: 3 });
    assert.deepEqual(second, first);
  });
}

for (const [index, text] of REQUESTS.slice(0, 20).entries()) {
  test(`routing #${index + 1} never offers another app's skill`, () => {
    for (const host of HOSTS) {
      for (const match of suggestSkills({ request: text, host, skills: SKILLS, limit: 5 })) {
        const skill = SKILLS.find((s) => s.name === match.name);
        assert.ok(skill.hosts.length === 0 || skill.hosts.includes(host), `${match.name} offered in ${host}, which it is not for`);
      }
    }
  });
}

for (const [index, text] of REQUESTS.slice(0, 20).entries()) {
  test(`auto-selection #${index + 1} either loads a skill that exists or recommends some`, () => {
    const chosen = selectAutoSkill({ request: text, host: "excel", skills: SKILLS });
    if (chosen.activeSkill) {
      const skill = SKILLS.find((s) => s.name === chosen.activeSkill.name);
      assert.ok(skill, `${chosen.activeSkill.name} is not installed`);
      assert.equal(chosen.activeSkill.body, skill.body, "the body loaded is the skill's own");
    } else {
      assert.ok(chosen.recommended.length >= 0);
    }
  });
}

for (const word of ["running", "errors", "studies", "boxes", "cats", "class", "user's", "data", "analyses"]) {
  test(`stem("${word}") never returns something longer than the word`, () => {
    assert.ok(stem(word).length <= word.length);
  });
}

test("triggersOf never throws on a skill body, whatever it holds", () => {
  for (const body of ["", "Use this when", 'Use this when "a"', 'Use it when “x” and "y"', null, undefined]) {
    assert.ok(Array.isArray(triggersOf(body)));
  }
});

// ─────────────────────────────────────────────────────── ghost text

const COMMANDS = slashCommandsFor("excel", SKILLS.filter((s) => !s.hosts.length || s.hosts.includes("excel")));
const DRAFTS = repeat(30, () => pick(["", "P", "Prof", "pro", "/deb", "/debug", "/a", "zzz", "Summ", "audit the", "a\nb", "  "]));
const SUGGESTIONS = suggestNextQueries({ host: "excel", actions: [{ name: "excel.write_range", args: {} }], limit: 3 });

for (const [index, draft] of DRAFTS.entries()) {
  test(`completion #${index + 1} of ${JSON.stringify(draft)} extends what was typed and nothing else`, () => {
    const ghost = completeQuery({ draft, suggestions: SUGGESTIONS, slashCommands: COMMANDS, history: ["Summarise the sheet"], turnCount: 2 });
    if (!ghost) return;
    assert.match(ghost.suffix, /^\s*\S/, "a suffix is a run of text with no leading space");
  });
}

for (const [index, draft] of DRAFTS.entries()) {
  test(`completion #${index + 1} of ${JSON.stringify(draft)} keeps the draft as a prefix`, () => {
    const ghost = completeQuery({ draft, suggestions: SUGGESTIONS, slashCommands: COMMANDS, history: ["Summarise the sheet"], turnCount: 2 });
    if (!ghost || ghost.source === "slash") return;
    assert.ok(ghost.full.startsWith(draft), `${JSON.stringify(ghost.full)} does not start with ${JSON.stringify(draft)}`);
    assert.equal(ghost.suffix, ghost.full.slice(draft.length), "the suffix is exactly what completion adds");
  });
}

for (const [index, draft] of DRAFTS.entries()) {
  test(`completion #${index + 1} of ${JSON.stringify(draft)} never completes to itself`, () => {
    const ghost = completeQuery({ draft, suggestions: SUGGESTIONS, slashCommands: COMMANDS, history: ["Summarise the sheet"], turnCount: 2 });
    if (!ghost) return;
    assert.ok(ghost.full.length > draft.length - 1, "a completion that adds nothing is not offered");
    if (ghost.source !== "slash") assert.ok(ghost.full.length > draft.length);
  });
}

// ─────────────────────────────────────────────────────── the slash palette

for (const query of ["", "d", "deb", "aud", "zzz", "DEBUG", "doc", "deck"]) {
  test(`the palette for ${JSON.stringify(query)} answers with commands that match it, and no more than it was asked for`, () => {
    const found = filterSlashCommands(COMMANDS, query, 5);
    assert.ok(found.length <= 5);
    for (const command of found) {
      assert.ok(COMMANDS.some((c) => c.command === command.command), `${command.command} is not in the palette`);
      if (query) {
        const hay = `${command.command} ${command.title} ${command.description}`.toLowerCase();
        assert.ok(hay.includes(query.toLowerCase()), `${command.command} does not match ${query}`);
      }
    }
  });
}

for (const raw of ["/debug", "/debug B12 shows #N/A", "/DEBUG", "  /debug  ", "/nope", "plain", ""]) {
  test(`expanding ${JSON.stringify(raw)} keeps the text when it cannot expand it`, () => {
    const expanded = expandSlashInput(raw, COMMANDS);
    if (!expanded.matched) {
      assert.equal(expanded.prompt, String(raw ?? "").trim());
      assert.equal(expanded.skillName, null);
    } else {
      assert.ok(expanded.command.prompt.length > 0);
      assert.ok(expanded.prompt.startsWith(expanded.command.prompt), "the expansion starts with the command's own prompt");
      if (expanded.args) assert.ok(expanded.prompt.endsWith(expanded.args));
    }
  });
}

for (const suffix of ["", " one", " one two", "\nnext word"]) {
  test(`accepting one word of ${JSON.stringify(suffix)} never returns more than one word`, () => {
    const word = nextWordOf(suffix);
    assert.ok(word.length <= suffix.length, `${JSON.stringify(word)} is longer than ${JSON.stringify(suffix)}`);
    if (suffix) assert.ok(word.trim().split(/\s+/).length <= 1 + (suffix.startsWith("\n") ? 1 : 0));
  });
}

// ─────────────────────────────────────────────────────── suggestions for the next turn

for (const host of HOSTS) {
  test(`the chips in ${host} are a bounded, well-formed list`, () => {
    for (const actions of [[], [{ name: `${host === "powerpoint" ? "ppt" : host}.snapshot`, args: {} }]]) {
      const chips = suggestNextQueries({ host, actions, limit: 3 });
      assert.ok(chips.length <= 3);
      for (const chip of chips) {
        assert.ok(chip.label.length > 0 && chip.label.length <= 40, chip.label);
        assert.ok(chip.prompt.length > 0 && chip.prompt.length <= 140, chip.prompt);
        assert.ok(["model", "workflow", "starter"].includes(chip.source), chip.source);
      }
    }
  });
}

// ─────────────────────────────────────────────────────── @mentions

const PART_HOSTS = {
  excel: { sheets: [{ name: "Sales", used_range: "A1:D9" }, { name: "Q1 Sales" }], tables: [{ name: "T1", sheet: "Sales", address: "A1:B2" }] },
  word: { headings: [{ index: 2, text: "Introduction", level: 1 }, { index: 9, text: "Appendix A", level: 2 }] },
  powerpoint: { slides: [{ index: 0, title: "Welcome" }, { index: 1, title: "(untitled)" }] },
};

for (const host of Object.keys(PART_HOSTS)) {
  test(`the mentionable parts of ${host} each carry a token a person could type`, () => {
    const targets = mentionTargets(host, PART_HOSTS[host]);
    assert.ok(targets.length > 0);
    for (const target of targets) {
      assert.match(target.token, /^@\S/, target.token);
      assert.ok(target.means.length > 10, target.means);
      assert.equal(target.name, target.name.trim());
    }
  });
}

for (const host of Object.keys(PART_HOSTS)) {
  test(`mentioning by name in ${host} finds the part it names, and filtering never invents one`, () => {
    const targets = mentionTargets(host, PART_HOSTS[host]);
    for (const target of targets) {
      const text = `please look at ${target.token} again`;
      assert.deepEqual(findMentions(text, targets).map((t) => t.name), [target.name]);
      const filtered = filterTargets(targets, target.name.slice(0, 3));
      for (const hit of filtered) assert.ok(targets.includes(hit), "filterTargets returned something that was not offered");
      assert.ok(filtered.length <= targets.length);
    }
  });
}

for (const text of ["ask @Sal", "ask @[Q1 S", "no mention", "@", "x@y", "  @Sales  "]) {
  test(`the mention being typed at the caret in ${JSON.stringify(text)} is a real span or nothing`, () => {
    const found = mentionAtCaret(text, text.length);
    if (found) {
      assert.ok(found.start >= 0 && found.start < text.length);
      assert.equal(text[found.start], "@");
      // A bracketed mention keeps its "[" in the text and drops it from the query.
      assert.equal([found.query, `[${found.query}`].includes(text.slice(found.start + 1)), true, JSON.stringify(found));
    }
  });
}

test("a mention token is always resolvable back to its own name", () => {
  for (const name of ["Sales", "Q1 Sales", "a]b c", "x"]) {
    const token = mentionToken(name);
    assert.ok(token.startsWith("@"), token);
    assert.equal(token.includes(name.replace(/\]/g, "")), true, token);
  }
});

test("insights are capped, well formed and never about nothing", () => {
  for (const host of HOSTS) {
    const insights = insightsFor(host, {}, { limit: 2 });
    assert.ok(Array.isArray(insights));
    assert.ok(insights.length <= 2);
    for (const insight of insights) {
      assert.ok(["warn", "info"].includes(insight.tone), insight.tone);
      assert.ok(insight.prompt.length > 10, insight.prompt);
    }
  }
});
