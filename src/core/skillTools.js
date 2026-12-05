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
export function createSkillTools({ host = null, skills = () => [], load }) {
  const installed = () => skills() ?? [];

  /** A name as the model wrote it — exact, spaces/underscores for hyphens, or short slug without host prefix. */
  const resolve = (wanted) => {
    const w = String(wanted ?? "").trim().replace(/^\/+/, "");
    const norm = (s) => String(s).toLowerCase().replace(/[\s_]+/g, "-");
    const stripHost = (s) => norm(s).replace(/^(excel|word|ppt|outlook)-/, "");
    const wn = norm(w);
    return (
      installed().find((s) => s.name === w) ??
      installed().find((s) => norm(s.name) === wn) ??
      installed().find((s) => stripHost(s.name) === wn) ??
      null
    );
  };

  return {
    handles: (name) => SKILL_TOOLS.has(name),

    async run(name, args = {}) {
      if (name === "meta.skills_list") {
        return { skills: installed().map(({ name: n, description }) => ({ name: n, description })) };
      }
      if (name === "meta.skills_suggest") {
        const found = suggestSkills({ request: args.request ?? "", host: args.host ?? host, skills: installed(), limit: 3 });
        return found.length
          ? { suggestions: found.map(({ name: n, description, reason }) => ({ name: n, description, reason })) }
          : { suggestions: [], note: "no installed skill fits this request; do it directly with the document's own tools" };
      }
      if (name === "meta.skills_load") {
        const skill = resolve(args.name);
        if (!skill) {
          // The list is the repair: a model that guessed "model-audit" can pick the real name.
          const names = installed().map((s) => s.name);
          throw new HostError(CODES.INVALID, `there is no skill “${args.name ?? ""}”; installed here: ${names.join(", ") || "none"}`);
        }
        return { name: skill.name, body: await load(skill.name) };
      }
      throw new HostError(CODES.UNSUPPORTED, `${name} is not a skill tool`);
    },
  };
}
