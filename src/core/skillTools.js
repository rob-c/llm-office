// The skill meta-tools — meta.skills_list, meta.skills_load, meta.skills_suggest — in one
// place, so the pane and the skill benchmark (scripts/skill-bench.mjs) run the same code.
//
// They are offered to the model on every turn. Until 2026-12-01 the pane answered only
// two of them itself and sent skills_suggest on to the host adapter, which refused it as
// "not implemented": a tool the model was told about failed every time it was used.

import { HostError, CODES } from "./errors.js";
import { suggestSkills } from "./skillsRouter.js";

export const SKILL_TOOLS = new Set(["meta.skills_list", "meta.skills_load", "meta.skills_suggest"]);

/**
 * @param {object} opts
 * @param {string} opts.host                        the host the pane runs in
 * @param {() => Array<{name, description, hosts?}>} opts.skills  what is installed, for this host
 * @param {(name: string) => Promise<string>} opts.load          a skill's body, by its exact name
 */
function normaliseHost(host) {
  if (!host) return null;
  const h = String(host).toLowerCase();
  return h === "ppt" ? "powerpoint" : h;
}

export function createSkillTools({ host = null, skills = () => [], load, supportedVerbs = null }) {
  const canonicalHost = normaliseHost(host);
  const matchesHost = (s) => {
    const hosts = (s?.hosts ?? []).map(normaliseHost).filter(Boolean);
    return !canonicalHost || !hosts.length || hosts.includes(canonicalHost);
  };
  const allInstalled = () => skills() ?? [];
  const prioritised = () => {
    const all = allInstalled();
    return canonicalHost ? [...all.filter(matchesHost), ...all.filter((s) => !matchesHost(s))] : all;
  };

  /** A name as the model wrote it — exact, spaces/underscores for hyphens, or short slug without host prefix. */
  const resolve = (wanted) => {
    const w = String(wanted ?? "").trim().replace(/^\/+/, "");
    const norm = (s) => String(s).toLowerCase().replace(/[\s_]+/g, "-");
    const stripHost = (s) => norm(s).replace(/^(excel|word|ppt|powerpoint|outlook)-/, "");
    const wn = norm(w);
    const ordered = prioritised();
    return (
      ordered.find((s) => s.name === w) ??
      ordered.find((s) => norm(s.name) === wn) ??
      ordered.find((s) => stripHost(s.name) === wn) ??
      null
    );
  };

  return {
    handles: (name) => SKILL_TOOLS.has(name),

    async run(name, args = {}) {
      if (name === "meta.skills_list") {
        return { skills: prioritised().map(({ name: n, description }) => ({ name: n, description })) };
      }
      if (name === "meta.skills_suggest") {
        const found = suggestSkills({
          request: args.request ?? "",
          host: normaliseHost(args.host) ?? canonicalHost,
          skills: allInstalled(),
          supportedVerbs,
          limit: 3,
        });
        return found.length
          ? { suggestions: found.map(({ name: n, description, reason }) => ({ name: n, description, reason })) }
          : { suggestions: [], note: "no installed skill fits this request; do it directly with the document's own tools" };
      }
      if (name === "meta.skills_load") {
        const skill = resolve(args.name);
        if (!skill) {
          // The list is the repair: a model that guessed "model-audit" can pick the real name.
          const names = prioritised().map((s) => s.name);
          throw new HostError(CODES.INVALID, `there is no skill “${args.name ?? ""}”; installed here: ${names.join(", ") || "none"}`);
        }
        return { name: skill.name, body: await load(skill.name) };
      }
      throw new HostError(CODES.UNSUPPORTED, `${name} is not a skill tool`);
    },
  };
}
