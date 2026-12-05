// Every keyword in the shipped skill library, one test each.
//
// Routing leans on `keywords:` in each SKILL.md, so the library's own data is the thing that has to
// keep working: a fat-fingered keyword, or a word another skill in the same host already claims,
// quietly sends a request to the wrong playbook. The rule asserted here is the one an author relies
// on — *this word, on its own, in this app, surfaces this skill* — with the exceptions spelled out
// rather than averaged away.

import assert from "node:assert/strict";
import test from "node:test";
import { suggestSkills } from "../src/core/skillsRouter.js";
import { inlineSkills } from "../scripts/build.mjs";

const SKILLS = inlineSkills();

/** The host a keyword is used in: the first one the skill declares. */
const hostOf = (skill) => skill.hosts[0];
const find = (keyword, skill) => suggestSkills({ request: keyword, host: hostOf(skill), skills: SKILLS, limit: 3 });

/**
 * Keywords that do not put their own skill first. Reaching a decision needs more than one word, which
 * is the right answer for a word as broad as "report" or "deck" — so these are checked for being
 * *reachable* (in the top three) instead.
 */
const SHARED = new Map([
  ["excel-dashboard-builder:report", "excel-to-word-report"],
  ["excel-data-profiler:duplicates", "excel-data-cleanup"],
  ["outlook-meeting-prep:calendar invite", "outlook-schedule"],
  ["ppt-diagram-builder:kpi cards", "ppt-visual-polish"],
  ["ppt-visual-polish:deck", "ppt-deck-outline"],
  ["word-academic-polish:report", "excel-to-word-report"],
  ["word-redline-summary:reviewer comments", "word-comment-triage"],
]);

/**
 * Keywords that currently route nowhere at all. Every shipped keyword now routes cleanly.
 */
const INERT = new Map();

// ─────────────────────────────────────────────────────── one test per keyword

for (const skill of SKILLS) {
  for (const keyword of skill.keywords) {
    const key = `${skill.name}:${keyword}`;
    const shared = SHARED.get(key);
    const inert = INERT.get(key);

    if (inert) {
      test(`${skill.name}: “${keyword}” routes nowhere on its own, and the skill's other keywords make up for it`, () => {
        assert.deepEqual(find(keyword, skill), [], `“${keyword}” now routes somewhere — delete it from INERT`);
        // The skill is still reachable by the words around it, which is what makes this survivable.
        const nearby = suggestSkills({ request: inert.join(" "), host: hostOf(skill), skills: SKILLS, limit: 3 });
        assert.ok(nearby.some((match) => match.name === skill.name), `“${inert.join(" ")}” no longer finds ${skill.name}`);
      });
      continue;
    }

    test(`${skill.name}: “${keyword}” surfaces it in ${hostOf(skill)}${shared ? ` (behind ${shared}, which claims the word)` : ""}`, () => {
      const found = find(keyword, skill);
      const rank = found.findIndex((match) => match.name === skill.name);
      assert.ok(rank >= 0, `“${keyword}” did not find ${skill.name} at all: ${JSON.stringify(found.map((f) => f.name))}`);
      if (shared) {
        assert.equal(rank, 1, `“${keyword}” is shared with ${shared}, so it should be their second answer, not their first`);
        assert.equal(found[0].name, shared);
      } else {
        assert.equal(rank, 0, `“${keyword}” should surface ${skill.name} first, but ${found[0].name} won`);
      }
    });
  }
}

// ─────────────────────────────────────────────────────── the library as a whole

test("the library has the keywords it says it has, and every skill has at least three", () => {
  assert.ok(SKILLS.length >= 30, `${SKILLS.length} skills`);
  for (const skill of SKILLS) assert.ok(skill.keywords.length >= 3, `${skill.name}: ${skill.keywords.length}`);
});

test("a keyword is only shared between skills that live in different apps, or is listed as shared", () => {
  const owner = new Map();
  for (const skill of SKILLS) {
    for (const keyword of skill.keywords) {
      const key = keyword.toLowerCase();
      const seen = owner.get(key);
      if (!seen) {
        owner.set(key, skill);
        continue;
      }
      const sameHost = seen.hosts.some((host) => skill.hosts.includes(host));
      const listed = SHARED.has(`${seen.name}:${keyword}`) || SHARED.has(`${skill.name}:${keyword}`);
      assert.equal(sameHost ? listed : true, true, `“${keyword}” is used by ${seen.name} and ${skill.name} in the same app, and neither is listed as shared`);
    }
  }
});

test("every keyword is trimmed and single-spaced, and carries no capitals but the pronoun and error codes", () => {
  for (const skill of SKILLS) {
    for (const keyword of skill.keywords) {
      assert.equal(keyword, keyword.trim(), `${skill.name}: “${keyword}” has space around it`);
      assert.equal(/\s{2,}/.test(keyword), false, `${skill.name}: “${keyword}” has a double space`);
      // "what should I say" and "#N/A" are spelled the way a person or Excel spells them; everything
      // else is lower case, because routing lower-cases the request before matching.
      const stray = keyword.replace(/\bI\b/g, "i").replace(/#\S*/g, "");
      assert.equal(stray, stray.toLowerCase(), `${skill.name}: “${keyword}” has a stray capital`);
    }
  }
});

test("a skill is never routed to a request built from another app's keywords", () => {
  for (const skill of SKILLS) {
    const foreign = SKILLS.find((other) => !other.hosts.some((host) => skill.hosts.includes(host)));
    if (!foreign) continue;
    const found = suggestSkills({ request: foreign.keywords.join(" "), host: hostOf(skill), skills: SKILLS, limit: 3 });
    assert.equal(found.some((match) => match.name === foreign.name), false, `${skill.name} was answered by ${foreign.name}`);
  }
});

test("an empty or generic request is answered by nothing at all", () => {
  for (const request of ["", "the and of", "please", "do it"]) {
    assert.deepEqual(suggestSkills({ request, host: "excel", skills: SKILLS, limit: 3 }), [], request);
  }
});
