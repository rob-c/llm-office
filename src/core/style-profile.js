// Document style profile: read-only summary of a file's existing formatting conventions.
//
// Rules:
//   - Only conventions observed more than once (count > 1) are reported.
//   - A number format shared by >=60% of formatted cells is stated as *the* format;
//     otherwise the top two are listed with their counts so the model sees it is a mix.
//   - In Word, the selection paragraph's style wins over the document's most common style
//     when they differ.
//   - In PowerPoint, theme colours/fonts and dominant typography come from ppt.read_theme
//     and slide geometry.

const IGNORED_NUMBER_FORMATS = new Set(["", "general", "@"]);

function countItems(raw, { ignore = null } = {}) {
  const counts = new Map();
  const add = (value, weight = 1) => {
    const text = String(value ?? "").trim();
    if (!text) return;
    if (ignore && ignore.has(text.toLowerCase())) return;
    counts.set(text, (counts.get(text) ?? 0) + weight);
  };
  if (Array.isArray(raw)) {
    for (const item of raw) {
      if (Array.isArray(item)) {
        for (const cell of item) add(cell, 1);
      } else if (item && typeof item === "object") {
        const key = item.sample ?? item.name ?? item.format;
        const n = Number(item.count);
        add(key, Number.isFinite(n) && n > 0 ? n : 1);
      } else {
        add(item, 1);
      }
    }
  } else if (typeof raw === "string") {
    add(raw, 1);
  }
  return [...counts.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
}

function normaliseTheme(raw) {
  if (!raw || typeof raw !== "object") return null;
  const name = String(raw.name ?? raw.master ?? "").trim() || null;
  const rawPalette = raw.palette ?? raw.colours ?? raw.colors ?? null;
  let palette = [];
  if (Array.isArray(rawPalette)) {
    palette = rawPalette.map((c) => String(c ?? "").trim()).filter(Boolean).slice(0, 8);
  } else if (rawPalette && typeof rawPalette === "object") {
    palette = Object.entries(rawPalette)
      .filter(([, v]) => String(v ?? "").trim())
      .map(([k, v]) => `${k}: ${String(v).trim()}`)
      .slice(0, 8);
  }
  let rawFonts = [];
  if (Array.isArray(raw.fonts)) {
    rawFonts = raw.fonts.map((v) => String(v ?? "").trim()).filter(Boolean);
  } else if (raw.fonts && typeof raw.fonts === "object") {
    rawFonts = Object.entries(raw.fonts)
      .filter(([, v]) => String(v ?? "").trim())
      .map(([k, v]) => `${k}: ${String(v).trim()}`);
  }
  if (!name && !palette.length && !rawFonts.length) return null;
  return { name, palette, fonts: rawFonts };
}

/**
 * Build a normalised style profile from host read results.
 * Returns `{}` when no usable conventions exist.
 *
 * @param {{ host?: string, formats?: unknown, styles?: unknown, theme?: object, tableStyles?: unknown, selectionStyle?: string }} facts
 */
export function profileFromFacts({ host = "excel", formats, styles, theme, tableStyles, selectionStyle } = {}) {
  const formatEntries = countItems(formats, { ignore: IGNORED_NUMBER_FORMATS });
  const totalFormatted = formatEntries.reduce((sum, [, count]) => sum + count, 0);
  const numberFormats = formatEntries
    .filter(([, count]) => count > 1)
    .map(([sample, count]) => ({ sample, count, share: count / totalFormatted }));

  const styleEntries = countItems(styles);
  const repeatedStyles = styleEntries
    .filter(([, count]) => count > 1)
    .map(([name, count]) => ({ name, count }));

  const cleanSelectionStyle = String(selectionStyle ?? "").trim() || null;
  const cleanTheme = normaliseTheme(theme);

  const tableEntries = countItems(tableStyles).filter(([, count]) => count > 1);
  const cleanTableStyles = tableEntries.map(([name, count]) => ({ name, count }));

  const notes = [];
  if (host === "word" && cleanSelectionStyle) {
    const topDoc = repeatedStyles[0]?.name ?? null;
    if (topDoc && topDoc.toLowerCase() !== cleanSelectionStyle.toLowerCase()) {
      notes.push(`Selection uses “${cleanSelectionStyle}” (overrides document majority “${topDoc}”).`);
    } else {
      notes.push(`Selection uses “${cleanSelectionStyle}”.`);
    }
  }

  if (!numberFormats.length && !repeatedStyles.length && !cleanSelectionStyle && !cleanTheme && !cleanTableStyles.length) {
    return {};
  }

  return {
    host: host === "ppt" ? "powerpoint" : host,
    numberFormats,
    styles: repeatedStyles,
    selectionStyle: cleanSelectionStyle,
    theme: cleanTheme,
    tableStyles: cleanTableStyles,
    notes,
  };
}

/** True when a single number format accounts for at least 60% of formatted cells. */
export function dominates(profile) {
  const top = profile?.numberFormats?.[0];
  return Boolean(top && top.share >= 0.6);
}

/**
 * Render the style profile as an advisory system-prompt clause.
 * Returns "" when the profile has nothing concrete to state.
 *
 * @param {object | null | undefined} profile
 * @param {{ limit?: number }} [opts]
 */
export function styleProfileClause(profile, { limit = 6 } = {}) {
  if (!profile || typeof profile !== "object") return "";
  const lines = [];

  const nf = Array.isArray(profile.numberFormats) ? profile.numberFormats : [];
  if (nf.length) {
    if (dominates(profile)) {
      const top = nf[0];
      lines.push(`Number format: use "${top.sample}" (${Math.round(top.share * 100)}% of formatted cells, ${top.count} cells).`);
    } else {
      const pair = nf.slice(0, 2).map((item) => `"${item.sample}" (${item.count})`).join(" and ");
      lines.push(`Number formats are mixed: ${pair}. Match the adjacent column or block.`);
    }
  }

  const styles = Array.isArray(profile.styles) ? profile.styles : [];
  if (profile.selectionStyle) {
    const top = styles[0];
    if (top && top.name.toLowerCase() !== profile.selectionStyle.toLowerCase()) {
      lines.push(`Paragraph style at selection: "${profile.selectionStyle}" — keep writing in "${profile.selectionStyle}" here (document majority is "${top.name}").`);
    } else {
      lines.push(`Paragraph style at selection: "${profile.selectionStyle}".`);
    }
  }
  if (styles.length) {
    const listed = styles.slice(0, 4).map((s) => `"${s.name}" (${s.count})`).join(", ");
    lines.push(`Document styles in use: ${listed}.`);
  }

  if (profile.theme) {
    if (profile.theme.name) lines.push(`Theme: "${profile.theme.name}".`);
    if (profile.theme.palette?.length) lines.push(`Theme palette: ${profile.theme.palette.join(", ")}.`);
    if (profile.theme.fonts?.length) lines.push(`Theme fonts: ${profile.theme.fonts.join(", ")}.`);
  }

  const tables = Array.isArray(profile.tableStyles) ? profile.tableStyles : [];
  if (tables.length) {
    lines.push(`Table styles in use: ${tables.slice(0, 3).map((t) => `"${t.name}" (${t.count})`).join(", ")}.`);
  }

  if (!lines.length) return "";
  const capped = lines.slice(0, Math.max(1, limit));
  return `CONVENTIONS IN THIS DOCUMENT (follow them unless the user asks otherwise):\n${capped.map((line) => `- ${line}`).join("\n")}`;
}
