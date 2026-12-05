// The whole action catalogue: the registry plus every host's verbs.
//
// A pane loads only the host it runs in (hosts/<host>/verbs.js, with its adapter). The
// MCP relay, the scripts and the tests need all three, and import this instead.

import "../hosts/excel/verbs.js";
import "../hosts/word/verbs.js";
import "../hosts/powerpoint/verbs.js";
import "../hosts/outlook/verbs.js";
import { verbNames } from "./verbs.js";

export * from "./verbs.js";

/** Every verb name, each host's in catalogue order, the meta-tools last. */
export const VERB_NAMES = verbNames();
