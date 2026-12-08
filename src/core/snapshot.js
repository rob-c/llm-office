// Document snapshots: the small, token-budgeted description of the open file
// that goes with every turn. Not a dump of the document — a map of it.

export function estimateTokens(text) {
  return Math.max(1, Math.ceil(String(text).length / 4));
}

export function clip(text, max) {
  const s = String(text ?? "");
  return s.length <= max ? s : `${s.slice(0, max)}…`;
}

function sliceOutlineKeepingActive(outline, max) {
  const list = outline ?? [];
  if (list.length <= max) return list;
  const head = list.slice(0, max);
  const active = list.find((s) => s?.active);
  if (active && !head.includes(active)) {
    return [...head.slice(0, Math.max(0, max - 1)), active];
  }
  return head;
}

/**
 * Trim a structured snapshot until it fits the budget, in a fixed order:
 * counts first, then outline detail, then the selection.
 */
export function fitToBudget(data, { budgetTokens = 1500, render }) {
  const totalOutline = (data.outline ?? []).length;
  const attempts = [
    (d) => d,
    (d) => ({ ...d, outline: sliceOutlineKeepingActive(d.outline, 40), totalOutline, trimmed: "outline" }),
    (d) => ({ ...d, outline: sliceOutlineKeepingActive(d.outline, 20), totalOutline, trimmed: "outline" }),
    (d) => ({
      ...d,
      outline: sliceOutlineKeepingActive(d.outline, 10),
      namedRanges: (d.namedRanges ?? []).slice(0, 10),
      selection: null,
      totalOutline,
      trimmed: "selection",
    }),
    (d) => ({
      ...d,
      outline: sliceOutlineKeepingActive(d.outline, 5).map((s) =>
        s && typeof s === "object" && ("tables" in s || "charts" in s) ? { ...s, tables: [], charts: 0 } : s,
      ),
      namedRanges: [],
      selection: null,
      tables: [],
      charts: [],
      totalOutline,
      trimmed: "minimal",
    }),
  ];
  let last = null;
  for (const attempt of attempts) {
    const candidate = attempt(data);
    const text = render(candidate);
    last = { data: candidate, text, tokens: estimateTokens(text) };
    if (last.tokens <= budgetTokens) return last;
  }
  return last;
}

export function excelSnapshotText(d) {
  const lines = [`# ${d.title || "workbook"} (Excel)`];
  if (d.size) lines.push(`Size: ${d.size.value} ${d.size.unit}`);
  const totalSheets = d.totalOutline ?? (d.outline ?? []).length;
  lines.push(`Sheets (${totalSheets}):`);
  for (const s of d.outline ?? []) {
    const bits = [`used ${s.used ?? "empty"}`];
    if (s.tables?.length) bits.push(`tables: ${s.tables.join(", ")}`);
    if (s.charts) bits.push(`charts: ${s.charts}`);
    lines.push(`- ${s.name} — ${bits.join("; ")}${s.active ? "  ← active" : ""}`);
  }
  if (d.namedRanges?.length) lines.push(`Named ranges: ${d.namedRanges.join(", ")}`);
  if (d.selection) {
    lines.push(`Selection: ${d.selection.sheet}!${d.selection.address}${d.selection.values ? " with values" : ""}`);
  }
  if (d.calculation === "manual") {
    lines.push("Calculation: manual — the user's own edits are not recalculated until they press F9, so values can be out of date. excel.calculate brings them up to date.");
  }
  if (d.locale) {
    lines.push(`Locale: ${d.locale.name || "not English"} — this Excel shows numbers as 1${d.locale.group ?? ""}234${d.locale.decimal}5 and formulas with ";" between arguments. Through these tools it is always the other way: numbers are JSON numbers (1234.5), and formulas are English syntax (commas, English function names). Excel translates for the user.`);
  }
  if (d.trimmed) lines.push("(outline trimmed to fit the context budget)");
  return lines.join("\n");
}

export function wordSnapshotText(d) {
  const lines = [`# ${d.title || "document"} (Word)`];
  lines.push(`${d.size?.value ?? 0} ${d.size?.unit ?? "paragraphs"}`);
  if (d.track_changes != null) {
    lines.push(`Track Changes: ${d.track_changes === true ? "on" : d.track_changes === false ? "off" : String(d.track_changes)}`);
  }
  if (d.selection) {
    const where = typeof d.selection.paragraphIndex === "number" ? ` at ¶${d.selection.paragraphIndex}` : "";
    const styleLabel = d.selection.style ? `style “${d.selection.style}”` : "selection";
    lines.push(`Selection: ${styleLabel}${where}`);
    if (d.selection.text) lines.push(`Selected text: ${clip(d.selection.text, 400)}`);
  }
  lines.push(`Outline (${(d.outline ?? []).length} headings):`);
  for (const h of d.outline ?? []) lines.push(`- ¶${h.index} “${clip(h.text, 100)}” — ${h.style}`);
  if (d.trimmed) lines.push("(outline trimmed to fit the context budget)");
  return lines.join("\n");
}

export function pptSnapshotText(d) {
  const lines = [`# ${d.title || "presentation"} (PowerPoint)`];
  lines.push(`${d.size?.value ?? 0} slides`);
  lines.push("Slides:");
  const outline = d.outline ?? [];
  for (const s of outline) lines.push(`- ${s.index + 1}. “${clip(s.title, 80)}” — ${s.shapes} shapes`);
  if (typeof d.current === "number") lines.push(`Current slide: ${d.current + 1}`);
  const listed = outline.length;
  if (d.size?.value > listed) {
    if (listed === 0) {
      lines.push(`(0 of ${d.size.value} slides are listed; ppt.snapshot with from and to lists any others)`);
    } else {
      const first = (outline[0]?.index ?? 0) + 1;
      const last = (outline[listed - 1]?.index ?? listed - 1) + 1;
      lines.push(`(slides ${first}–${last} of ${d.size.value} are listed; ppt.snapshot with from and to lists any others)`);
    }
  } else if (d.trimmed) lines.push("(outline trimmed to fit the context budget)");
  if (d.large) lines.push(d.large);
  return lines.join("\n");
}

export function outlookSnapshotText(d) {
  const kind = d.itemType === "appointment" ? "Calendar appointment" : "Email";
  const lines = [`# ${d.subject || "(no subject)"} (Outlook · ${kind} · ${d.mode || "read"})`];
  if (d.from?.email) lines.push(`From: ${d.from.name ? `${d.from.name} <${d.from.email}>` : d.from.email}`);
  if (d.organizer?.email) lines.push(`Organizer: ${d.organizer.name ? `${d.organizer.name} <${d.organizer.email}>` : d.organizer.email}`);
  if (d.to?.length) lines.push(`To: ${d.to.map((r) => r.email || r.name).join(", ")}`);
  if (d.cc?.length) lines.push(`CC: ${d.cc.map((r) => r.email || r.name).join(", ")}`);
  if (d.start) lines.push(`When: ${d.start}${d.end ? ` → ${d.end}` : ""}`);
  if (d.location) lines.push(`Location: ${d.location}`);
  if (d.attachments) lines.push(`Attachments: ${d.attachments}`);
  if (d.preview) lines.push("", clip(d.preview, 500));
  return lines.join("\n");
}

export function snapshotText(host, data) {
  // `null` is "Office has not answered yet", not a document with no fields: render it as an
  // empty one so the model is told there is nothing there rather than crashing the turn.
  const d = data ?? {};
  if (host === "excel") return excelSnapshotText(d);
  if (host === "word") return wordSnapshotText(d);
  if (host === "powerpoint" || host === "ppt") return pptSnapshotText(d);
  if (host === "outlook") return outlookSnapshotText(d);
  return JSON.stringify(d);
}
