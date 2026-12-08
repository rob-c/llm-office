// A colour a model writes, turned into the one shape every host takes.
//
// A model writes a colour as it thinks of one: `0277BD`, `#0277bd`, `#27B`, `"#1B5E20 "`.
// Office takes `#RRGGBB` and nothing else, and each adapter used to check that itself —
// so Word refused a bare `0277BD` and coloured half a table before it did (seen live,
// 2026-12-01). One normaliser, used by every host, is the fix: accept the ways a person
// writes a colour, refuse only what is not one, and say what the shape should have been.
//
// Absent (`undefined`, `null`, `""`) is not an error: it means "leave this colour alone".
// `none` is for the one place a colour argument may be switched off — an outline.

import { HostError, CODES } from "./errors.js";

// #RGB and #RRGGBB, with or without the hash, in any case.
const SHORT = /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/i;
const LONG = /^#?([0-9a-f]{6})$/i;

const shown = (text) => (String(text).length > 20 ? `${String(text).slice(0, 20)}…` : String(text));

/**
 * One colour argument as `#RRGGBB`.
 *
 * @param {unknown} value what the model sent
 * @param {string} [name] the argument's name, for the refusal message
 * @param {{none?: boolean}} [opts] `none: true` lets the word "none" through unchanged
 *        (an outline that is switched off is not a colour, it is the absence of one)
 * @returns {string|undefined} `#RRGGBB` uppercased, `"none"`, or undefined for absent
 * @throws {HostError} CODES.INVALID for anything that is not a colour
 */
export function normaliseColour(value, name = "colour", { none = false } = {}) {
  if (value === undefined || value === null) return undefined;
  const text = String(value).trim();
  if (!text) return undefined;
  if (none && text.toLowerCase() === "none") return "none";
  const short = SHORT.exec(text);
  if (short) return `#${short[1]}${short[1]}${short[2]}${short[2]}${short[3]}${short[3]}`.toUpperCase();
  const long = LONG.exec(text);
  if (long) return `#${long[1]}`.toUpperCase();
  throw new HostError(
    CODES.INVALID,
    `${name} must be a colour like #1B5E20 — six hex digits as #RRGGBB, or three as #RGB, with or without the #, in any case — and “${shown(text)}” is not`,
  );
}

/**
 * A list of colours as `#RRGGBB`, in order — a chart's series colours.
 *
 * @param {unknown} values what the model sent
 * @param {string} [name] the argument's name, for the refusal message
 * @returns {string[]|undefined} the colours, or undefined when nothing was sent
 */
export function normaliseColours(values, name = "colours") {
  if (values === undefined || values === null) return undefined;
  if (!Array.isArray(values)) throw new HostError(CODES.INVALID, `${name} is a list of colours, e.g. ["#1B5E20", "#C0CA33"]`);
  if (!values.length) return undefined;
  return values.map((value, i) => {
    const c = normaliseColour(value, `${name}[${i}]`);
    if (c === undefined) {
      throw new HostError(CODES.INVALID, `${name}[${i}] must be a colour like #1B5E20, not empty or missing`);
    }
    return c;
  });
}
