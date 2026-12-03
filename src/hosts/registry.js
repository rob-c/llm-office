// Which host are we in, and which adapter do we build?
//
// The pane loads one bundle for all hosts; this is where it decides what it is.

export const HOSTS = {
  excel: { kind: "excel", label: "Excel", officeHost: "Excel", adapter: "../hosts/excel/index.js" },
  word: { kind: "word", label: "Word", officeHost: "Word", adapter: "../hosts/word/index.js" },
  powerpoint: { kind: "powerpoint", label: "PowerPoint", officeHost: "PowerPoint", adapter: "../hosts/powerpoint/index.js" },
};

// Outlook is deliberately absent: no mailbox verbs, no Graph, no send path
// (docs/20 ADR-016). detectHost returns null for it, so the pane shows the
// "unsupported host" card rather than half-working.

/** Normalise whatever the host reports into one of our keys. */
export function detectHost(office = globalThis.Office, hostInfo = null) {
  const raw = hostInfo?.host ?? office?.context?.host ?? null;
  const name = String(raw ?? "").toLowerCase();
  if (name.includes("excel")) return "excel";
  if (name.includes("word")) return "word";
  if (name.includes("powerpoint")) return "powerpoint";
  if (!name) {
    if (typeof globalThis.Excel?.run === "function") return "excel";
    if (typeof globalThis.Word?.run === "function") return "word";
    if (typeof globalThis.PowerPoint?.run === "function") return "powerpoint";
  }
  return null;
}

/** Verbs this Office build can actually run, from the requirement sets. */
export function gateVerbs(verbs, { isSetSupported, requirements } = {}) {
  const supported = [];
  const unsupportedReasons = {};
  for (const [name, def] of Object.entries(verbs)) {
    if (!def.requires) {
      supported.push(name);
      continue;
    }
    const ok = isSetSupported ? isSetSupported(def.requires.set, def.requires.version) : true;
    if (ok) supported.push(name);
    else unsupportedReasons[name] = `${def.requires.set} ${def.requires.version} is not available in this version of ${HOSTS[def.host]?.label ?? def.host}`;
  }
  return { supported, unsupportedReasons };
}

/**
 * Build the adapter for this host. Adapters are imported lazily so a Word pane
 * never parses the Excel object model (and vice versa).
 */
export async function createAdapterFor(host, options = {}) {
  switch (host) {
    case "excel": {
      const { createExcelAdapter } = await import("./excel/index.js");
      return createExcelAdapter(options);
    }
    case "word": {
      const { createWordAdapter } = await import("./word/index.js");
      return createWordAdapter(options);
    }
    case "powerpoint": {
      const { createPptAdapter } = await import("./powerpoint/index.js");
      return createPptAdapter(options);
    }
    default:
      throw new Error(`no adapter for host ${host}`);
  }
}

export function hostLabel(host) {
  return HOSTS[host]?.label ?? host;
}
