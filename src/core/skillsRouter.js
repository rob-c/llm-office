// Which skill is worth offering for this request (docs/14 §8, docs/11 §8).
//
// Deliberately dumb and explainable — no embeddings, no network — but measured: the
// corpus in test/skill-corpus.mjs is how people really ask, and this has to get it right.
// The vocabulary comes from the skills themselves, so an author tunes routing in the
// SKILL.md, not here:
//   · `keywords:` in the front matter — words and phrases people use ("board pack",
//     "what changed", "#N/A"); the strongest signal;
//   · the quoted phrases of its "Use this when …" line;
//   · its name, then its description.
// A word that names a part of every document (sheet, cell, slide) never qualifies a skill
// on its own: "move slide 4 to the end" wants no playbook.

const STOP = new Set([
  "the", "a", "an", "and", "or", "of", "to", "in", "on", "for", "with", "this", "that", "these", "those",
  "is", "are", "be", "it", "its", "my", "me", "we", "you", "please", "can", "could", "would", "will",
  "make", "use", "using", "into", "from", "about", "all", "some", "any", "do", "does", "i", "i'm", "our",
  "there", "they", "their", "them", "what", "which", "how", "why", "when", "up", "out", "so", "but", "at", "by",
  "add", "put", "get", "set", "need", "want", "just", "each", "every", "now", "new", "one",
]);
const GENERIC = new Set(["sheet", "cell", "column", "row", "slide", "document", "workbook", "file", "page", "text", "number", "word", "title", "table", "chart", "formula", "spreadsheet", "data"]);

/** "#N/A", "#REF!" … are one token: they are the strongest sign of a formula problem. */
const normalise = (text) => String(text ?? "").toLowerCase().replace(/#(?:n\/a|ref!?|value!?|div\/0!?|name\??|num!?|null!?|spill!?|calc!?)/g, " xlerror ");

export function stem(word) {
  let w = word.replace(/'s$/, "");
  if (w.length > 4 && w.endsWith("ies")) return `${w.slice(0, -3)}y`;
  if (w.length > 6 && w.endsWith("er") && !w.endsWith("eer")) return w.slice(0, -2); // plainer, clearer, cleaner
  if (w.length > 5 && w.endsWith("ing")) w = w.slice(0, -3);
  else if (w.length > 4 && w.endsWith("ed")) w = w.slice(0, -2);
  else if (w.length > 3 && w.endsWith("es") && /(ss|x|ch|sh)es$/.test(w)) w = w.slice(0, -2);
  else if (w.length > 3 && w.endsWith("s") && !w.endsWith("ss")) w = w.slice(0, -1);
  return w;
}

function normaliseHost(host) {
  if (!host) return null;
  const h = String(host).toLowerCase();
  return h === "ppt" ? "powerpoint" : h;
}

function skillAllowedByVerbs(skill, supportedVerbs) {
  if (!Array.isArray(supportedVerbs) || !supportedVerbs.length) return true;
  if (skill.name === "ppt-speaker-notes") {
    return supportedVerbs.includes("ppt.get_notes") || supportedVerbs.includes("ppt.set_notes");
  }
  if (Array.isArray(skill.requiresVerbs) && skill.requiresVerbs.length) {
    return skill.requiresVerbs.every((v) => supportedVerbs.includes(v));
  }
  return true;
}

/** Every word, stemmed, in order (for phrases); and the ones that carry meaning. */
function tokens(text) {
  const raw = normalise(text).split(/[^a-z0-9+']+/).filter(Boolean);
  const all = raw.map(stem);
  const content = raw
    .filter((w) => w.length > 1 && !STOP.has(w))
    .map(stem)
    .filter((w) => w.length > 1 && !STOP.has(w));
  return { all, content };
}

const phraseIn = (haystack, phrase) => ` ${haystack.join(" ")} `.includes(` ${phrase.join(" ")} `);

/** The quoted phrases in a skill's "Use this when …" paragraph. */
export function triggersOf(body) {
  const para = /Use (?:this|it) when([\s\S]*?)(?:\n\s*\n|$)/.exec(String(body ?? ""))?.[1] ?? "";
  return [...para.matchAll(/["“]([^"”]{3,80})["”]/g)].map((m) => m[1]);
}

/**
 * @param {{request: string, host?: string, skills: Array<{name, description, hosts?, keywords?, triggers?}>, limit?: number}} opts
 * @returns {Array<{name, description, score, reason}>}
 */
export function suggestSkills({ request = "", host = null, skills = [], supportedVerbs = null, limit = 2 } = {}) {
  const asked = tokens(request);
  if (!asked.content.length) return [];
  const h = normaliseHost(host);

  const scored = [];
  for (const skill of skills) {
    const hosts = (skill.hosts ?? []).map(normaliseHost).filter(Boolean);
    if (h && hosts.length && !hosts.includes(h)) continue; // never another host's skill
    if (!skillAllowedByVerbs(skill, supportedVerbs)) continue;
    let score = 0;
    const hits = [];
    const matched = new Set(); // words a keyword already counted, so a name does not count them twice
    const hit = (points, why) => {
      score += points;
      hits.push(why);
    };

    for (const keyword of skill.keywords ?? []) {
      const k = tokens(keyword).all;
      if (!k.length) continue;
      // a phrase is more specific than any one word, so it outweighs one
      if (k.length > 1 ? phraseIn(asked.all, k) : asked.content.includes(k[0]) && !GENERIC.has(k[0])) {
        hit(k.length > 1 ? 6 : 4, keyword);
        for (const w of k) matched.add(w);
      }
    }
    for (const trigger of skill.triggers ?? []) {
      const t = new Set(tokens(trigger).content.filter((w) => !GENERIC.has(w)));
      const sharedCount = new Set(asked.content.filter((w) => t.has(w))).size;
      if (sharedCount >= 2) hit(4 + Math.min(2, sharedCount - 2), `“${trigger}”`);
    }
    const nameParts = tokens(skill.name.replace(/^(excel|word|ppt|powerpoint|outlook)-/, "")).content;
    for (const w of new Set(asked.content)) if (!GENERIC.has(w) && !matched.has(w) && nameParts.includes(w)) hit(3, w);
    // The description counts too — a skill installed without keywords must still be
    // reachable — but one shared word is an echo; two are a match.
    const described = new Set(tokens(skill.description).content);
    const echoed = [...new Set(asked.content)].filter((w) => !GENERIC.has(w) && described.has(w));
    score += echoed.length;
    if (!hits.length && echoed.length >= 2) hit(2, echoed.slice(0, 2).join(" "));

    if (!hits.length) continue; // a description echo alone is not a reason to offer a playbook
    if (h && hosts.includes(h)) score += 1;
    if (score < 4) continue;
    const unique = [...new Set(hits)].slice(0, 3);
    scored.push({ name: skill.name, description: skill.description, score, reason: `matches ${unique.join(", ")}` });
  }

  return scored.sort((a, b) => b.score - a.score || a.name.localeCompare(b.name)).slice(0, limit);
}

/**
 * Pick a high-confidence skill to pre-load automatically on turn 1 so the model follows
 * the exact playbook immediately without wasting a round-trip (or skipping skills_load).
 * Falls back to lightweight recommendations when the match is moderate or ambiguous.
 */
export function selectAutoSkill({ request = "", host = null, skills = [], supportedVerbs = null } = {}) {
  const matches = suggestSkills({ request, host, skills, supportedVerbs, limit: 2 });
  if (!matches.length) return { activeSkill: null, recommended: [] };
  const top = matches[0];
  const second = matches[1] ?? null;
  const clearLead = !second || top.score - second.score >= 3;
  if (top.score >= 8 && clearLead) {
    const full = skills.find((s) => s.name === top.name);
    if (full?.body) {
      return {
        activeSkill: { name: full.name, description: full.description, body: full.body, score: top.score, reason: top.reason },
        recommended: [],
      };
    }
  }
  return { activeSkill: null, recommended: matches };
}
