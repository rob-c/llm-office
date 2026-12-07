// A chart for a slide, drawn as a picture.
//
// PowerPoint's JavaScript API has no chart object: an add-in cannot create the native,
// editable kind. What it can do is put a picture on a slide — so the chart is drawn here
// as SVG (pure text, testable anywhere) and the adapter turns it into a PNG. It is honest
// about being a picture: the verb's result says so, and the numbers stay in the
// conversation for anyone who wants the editable chart built from a sheet instead.

export const CHART_TYPES = ["column", "bar", "line", "pie"];

// Used when the deck's own accent colours cannot be read.
export const DEFAULT_PALETTE = ["#2F6FDE", "#E8833A", "#3BA272", "#C94F7C", "#8B6FD6", "#D6A82F"];

const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
const round = (n) => Math.round(n * 100) / 100;
const short = (s, n) => (String(s).length > n ? `${String(s).slice(0, n - 1)}…` : String(s));

/** WCAG contrast ink (#FFFFFF or #1F2933) for a #RRGGBB fill, defaulting to white. */
function contrastInk(hexColor) {
  const hex = String(hexColor).replace(/^#/, "");
  if (!/^[0-9a-f]{6}$/i.test(hex)) return "#FFFFFF";
  const lin = (i) => {
    const c = parseInt(hex.slice(i, i + 2), 16) / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  };
  const L = 0.2126 * lin(0) + 0.7152 * lin(2) + 0.0722 * lin(4);
  return 1.05 / (L + 0.05) >= (L + 0.05) / 0.0637 ? "#FFFFFF" : "#1F2933";
}

/** Axis gridline and muted tick colours adapted for light or dark chart paper. */
function gridColours(paper) {
  const dark = contrastInk(paper) === "#FFFFFF";
  return dark
    ? { grid: "#334155", zero: "#64748B", muted: "#94A3B8" }
    : { grid: "#E3E8EE", zero: "#8894A3", muted: "#8894A3" };
}

/** Plot box and label layout shared by SVG and Canvas renderers. */
function plotGeometry({ type, categories, series, width, height, top, legendH, ticks }) {
  const horizontal = type === "bar";
  const showLabels = type !== "line" && series.length === 1 && categories.length <= 12;
  const hasNeg = ticks[0] < 0;
  const rawLabelW = horizontal ? Math.min(140, Math.max(...categories.map((c) => c.length)) * 6.5 + 12) : Math.max(...ticks.map((t) => compact(t).length)) * 7 + 14;
  const labelW = Math.min(rawLabelW, Math.max(24, width * 0.45));
  const rightPad = horizontal
    ? showLabels
      ? Math.min(72, Math.max(24, Math.max(...series[0].values.map((v) => compact(v).length)) * 7 + 14))
      : 22
    : 16;
  const topPad = !horizontal && showLabels ? 16 : 8;
  const bottomPad = horizontal ? 34 : showLabels && hasNeg ? 56 : 44;
  const plot = {
    x: 16 + labelW,
    y: top + topPad,
    w: Math.max(40, width - 16 - rightPad - labelW),
    h: Math.max(40, height - top - legendH - topPad - bottomPad + 8),
  };
  const catLabelOffset = !horizontal && showLabels && hasNeg ? 28 : 16;
  return { horizontal, showLabels, plot, catLabelOffset };
}

/** 1234567 → "1.2M": axis and data labels have little room. */
export function compact(n) {
  const a = Math.abs(n);
  if (a >= 1e9) return `${(n / 1e9).toFixed(1).replace(/\.0$/, "")}B`;
  if (a >= 1e6) return `${(n / 1e6).toFixed(1).replace(/\.0$/, "")}M`;
  if (a >= 1e4) return `${(n / 1e3).toFixed(1).replace(/\.0$/, "")}k`;
  if (a > 0 && a < 0.01) return String(Number(n.toPrecision(3)));
  return String(round(n));
}

/** Axis ticks at round numbers covering lo..hi (always including zero for bars). */
export function niceTicks(lo, hi, count = 5) {
  if (!(hi > lo)) hi = lo + 1;
  const raw = (hi - lo) / count;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw);
  const first = Math.floor(lo / step) * step;
  const ticks = [];
  for (let v = first; v <= hi + step * (1 - 1e-9); v += step) {
    const clean = Math.abs(v) < step * 1e-9 ? 0 : Number(v.toPrecision(10));
    ticks.push(clean);
  }
  return ticks;
}

/** What was asked for, checked: throws an Error whose message the model can act on. */
export function chartSpec(args = {}) {
  const type = args.chart_type ?? "column";
  if (!CHART_TYPES.includes(type)) throw new Error(`chart_type is one of ${CHART_TYPES.join(", ")}`);
  const categories = (args.categories ?? []).map((c) => String(c));
  const series = (args.series ?? []).map((s, i) => ({ name: String(s?.name ?? `Series ${i + 1}`), values: (s?.values ?? []).map(Number) }));
  if (!categories.length) throw new Error("a chart needs categories: the labels along the axis");
  if (!series.length) throw new Error("a chart needs at least one series: {name, values}");
  for (const s of series) {
    if (s.values.length !== categories.length) throw new Error(`series “${s.name}” has ${s.values.length} values for ${categories.length} categories`);
    if (s.values.some((v) => !Number.isFinite(v))) throw new Error(`series “${s.name}” has a value that is not a number`);
  }
  if (type === "pie") {
    if (series.length > 1) throw new Error("a pie chart shows one series; give one, or use a column chart");
    if (series[0].values.some((v) => v < 0)) throw new Error("a pie chart cannot show negative values");
    if (!series[0].values.some((v) => v > 0)) throw new Error("a pie chart needs at least one value above zero");
  }
  if (categories.length > 24) throw new Error("24 categories at most: beyond that a slide chart cannot be read");
  if (series.length > 6) throw new Error("six series at most");
  return { type, categories, series, title: args.title ? String(args.title) : "" };
}

/**
 * The chart as an SVG document.
 * @param {{type, categories, series, title}} spec  from chartSpec
 * @param {{width?: number, height?: number, palette?: string[], ink?: string, paper?: string}} [look]
 */
export function chartSvg(spec, { width = 640, height = 360, palette = DEFAULT_PALETTE, ink = "#1F2933", paper = "#FFFFFF" } = {}) {
  const { type, categories, series, title } = spec;
  const colours = Array.isArray(palette) && palette.length ? palette : DEFAULT_PALETTE;
  const colour = (i) => colours[i % colours.length];
  const font = `font-family="-apple-system, 'Segoe UI', Helvetica, Arial, sans-serif"`;
  const out = [`<svg width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">`, `<rect width="${width}" height="${height}" fill="${paper}"/>`];
  let top = 16;
  if (title) {
    out.push(`<text x="${width / 2}" y="30" text-anchor="middle" ${font} font-size="18" font-weight="600" fill="${ink}">${esc(short(title, 70))}</text>`);
    top = 48;
  }

  const legend = type === "pie" ? categories : series.length > 1 ? series.map((s) => s.name) : [];
  const legendH = legend.length ? 26 : 0;
  if (legend.length) {
    const each = Math.min(150, (width - 32) / legend.length);
    const start = (width - each * legend.length) / 2;
    legend.forEach((name, i) => {
      const x = start + i * each;
      out.push(`<rect x="${round(x)}" y="${height - 20}" width="10" height="10" rx="2" fill="${colour(i)}"/>`);
      out.push(`<text x="${round(x + 15)}" y="${height - 11}" ${font} font-size="11" fill="${ink}">${esc(short(name, Math.max(6, Math.floor(each / 7))))}</text>`);
    });
  }

  if (type === "pie") {
    const values = series[0].values;
    const total = values.reduce((a, b) => a + b, 0);
    const cx = width / 2;
    const cy = top + (height - top - legendH - 12) / 2;
    const r = Math.max(1, Math.min(width / 2 - 24, (height - top - legendH - 12) / 2 - 4));
    let angle = -Math.PI / 2;
    values.forEach((v, i) => {
      if (v <= 0) return;
      const sweep = (v / total) * Math.PI * 2;
      const [x1, y1] = [cx + r * Math.cos(angle), cy + r * Math.sin(angle)];
      const [x2, y2] = [cx + r * Math.cos(angle + sweep), cy + r * Math.sin(angle + sweep)];
      // One value is the whole pie: an arc from a point to itself draws nothing.
      if (sweep >= Math.PI * 2 - 1e-9) out.push(`<circle cx="${round(cx)}" cy="${round(cy)}" r="${round(r)}" fill="${colour(i)}"/>`);
      else out.push(`<path d="M${round(cx)},${round(cy)} L${round(x1)},${round(y1)} A${round(r)},${round(r)} 0 ${sweep > Math.PI ? 1 : 0} 1 ${round(x2)},${round(y2)} Z" fill="${colour(i)}" stroke="${paper}" stroke-width="1.5"/>`);
      if (v / total >= 0.06) {
        const mid = angle + sweep / 2;
        out.push(`<text x="${round(cx + r * 0.62 * Math.cos(mid))}" y="${round(cy + r * 0.62 * Math.sin(mid) + 4)}" text-anchor="middle" ${font} font-size="12" font-weight="600" fill="${contrastInk(colour(i))}">${Math.round((v / total) * 100)}%</text>`);
      }
      angle += sweep;
    });
    out.push("</svg>");
    return out.join("");
  }

  const all = series.flatMap((s) => s.values);
  // Bars start at zero — a bar that starts elsewhere lies about its length. A line may not.
  const lo = type === "line" ? Math.min(...all) : Math.min(0, ...all);
  const hi = type === "line" ? Math.max(...all) : Math.max(0, ...all);
  const ticks = niceTicks(lo, hi);
  const [min, max] = [ticks[0], ticks[ticks.length - 1]];
  const { horizontal, showLabels, plot, catLabelOffset } = plotGeometry({ type, categories, series, width, height, top, legendH, ticks });
  const scale = (v) => (v - min) / (max - min);
  const { grid, zero: zeroStroke, muted } = gridColours(paper);

  for (const t of ticks) {
    if (horizontal) {
      const x = round(plot.x + scale(t) * plot.w);
      out.push(`<line x1="${x}" y1="${plot.y}" x2="${x}" y2="${plot.y + plot.h}" stroke="${t === 0 ? zeroStroke : grid}" stroke-width="1"/>`);
      out.push(`<text x="${x}" y="${plot.y + plot.h + 16}" text-anchor="middle" ${font} font-size="11" fill="${muted}">${esc(compact(t))}</text>`);
    } else {
      const y = round(plot.y + plot.h - scale(t) * plot.h);
      out.push(`<line x1="${plot.x}" y1="${y}" x2="${plot.x + plot.w}" y2="${y}" stroke="${t === 0 ? zeroStroke : grid}" stroke-width="1"/>`);
      out.push(`<text x="${plot.x - 8}" y="${y + 4}" text-anchor="end" ${font} font-size="11" fill="${muted}">${esc(compact(t))}</text>`);
    }
  }

  const band = (horizontal ? plot.h : plot.w) / categories.length;
  const labelLimit = horizontal ? 20 : Math.max(4, Math.floor(band / 6.5));
  categories.forEach((name, i) => {
    if (horizontal) out.push(`<text x="${plot.x - 8}" y="${round(plot.y + band * (i + 0.5) + 4)}" text-anchor="end" ${font} font-size="11" fill="${ink}">${esc(short(name, labelLimit))}</text>`);
    else out.push(`<text x="${round(plot.x + band * (i + 0.5))}" y="${plot.y + plot.h + catLabelOffset}" text-anchor="middle" ${font} font-size="11" fill="${ink}">${esc(short(name, labelLimit))}</text>`);
  });

  if (type === "line") {
    series.forEach((s, si) => {
      const points = s.values.map((v, i) => [round(plot.x + band * (i + 0.5)), round(plot.y + plot.h - scale(v) * plot.h)]);
      out.push(`<polyline fill="none" stroke="${colour(si)}" stroke-width="2.5" stroke-linejoin="round" stroke-linecap="round" points="${points.map((p) => p.join(",")).join(" ")}"/>`);
      for (const [x, y] of points) out.push(`<circle cx="${x}" cy="${y}" r="3.5" fill="${paper}" stroke="${colour(si)}" stroke-width="2"/>`);
    });
  } else {
    const group = band * 0.72;
    const each = group / series.length;
    const zero = scale(0);
    series.forEach((s, si) => {
      s.values.forEach((v, i) => {
        const offset = band * i + (band - group) / 2 + each * si;
        const length = Math.abs(scale(v) - zero);
        if (horizontal) {
          const x = plot.x + Math.min(zero, scale(v)) * plot.w;
          out.push(`<rect x="${round(x)}" y="${round(plot.y + offset)}" width="${round(length * plot.w)}" height="${round(Math.max(1, each - 2))}" rx="2" fill="${colour(si)}"/>`);
        } else {
          const y = plot.y + plot.h - Math.max(zero, scale(v)) * plot.h;
          out.push(`<rect x="${round(plot.x + offset)}" y="${round(y)}" width="${round(Math.max(1, each - 2))}" height="${round(length * plot.h)}" rx="2" fill="${colour(si)}"/>`);
        }
      });
    });
    // With one series and room for it, say the numbers: a slide is read from a distance.
    if (showLabels) {
      series[0].values.forEach((v, i) => {
        if (horizontal) {
          const endX = plot.x + scale(v) * plot.w;
          const x = v < 0 ? round(endX - 5) : round(endX + 5);
          const anchor = v < 0 ? ` text-anchor="end"` : "";
          out.push(`<text x="${x}" y="${round(plot.y + band * (i + 0.5) + 4)}"${anchor} ${font} font-size="11" fill="${ink}">${esc(compact(v))}</text>`);
        } else {
          const endY = plot.y + plot.h - scale(v) * plot.h;
          const y = v < 0 ? round(endY + 13) : round(endY - 5);
          out.push(`<text x="${round(plot.x + band * (i + 0.5))}" y="${y}" text-anchor="middle" ${font} font-size="11" fill="${ink}">${esc(compact(v))}</text>`);
        }
      });
    }
  }
  out.push("</svg>");
  return out.join("");
}

/**
 * Draw the chart directly onto an HTML5 Canvas and return base64 PNG at 2× DPI so slides
 * stay sharp without needing an SVG XML namespace or data-URI image decode.
 */
export async function rasterize(specOrSvg, widthOrLook = 640, height = 360, scale = 2) {
  if (typeof document === "undefined") throw new Error("drawing a chart needs a browser");
  if (typeof specOrSvg !== "object" || !Array.isArray(specOrSvg?.categories) || !specOrSvg.categories.length || !Array.isArray(specOrSvg?.series) || !specOrSvg.series.length) {
    throw new Error("rasterize expects a valid chartSpec object with non-empty categories and series");
  }
  const spec = specOrSvg;
  const look = typeof widthOrLook === "object" && widthOrLook !== null ? widthOrLook : { width: widthOrLook, height };
  const width = Math.max(120, Number(look.width ?? 640));
  const h = Math.max(100, Number(look.height ?? 360));
  const palette = Array.isArray(look.palette) && look.palette.length ? look.palette : DEFAULT_PALETTE;
  const ink = look.ink ?? "#1F2933";
  const paper = look.paper ?? "#FFFFFF";
  const colour = (i) => palette[i % palette.length];
  const fontFace = "-apple-system, 'Segoe UI', Helvetica, Arial, sans-serif";

  const canvas = document.createElement("canvas");
  canvas.width = width * scale;
  canvas.height = h * scale;
  const ctx = canvas.getContext("2d");
  if (!ctx) throw new Error("canvas 2D context is unavailable");
  ctx.scale(scale, scale);

  ctx.fillStyle = paper;
  ctx.fillRect(0, 0, width, h);

  let top = 16;
  if (spec.title) {
    ctx.fillStyle = ink;
    ctx.font = `600 18px ${fontFace}`;
    ctx.textAlign = "center";
    ctx.textBaseline = "alphabetic";
    ctx.fillText(short(spec.title, 70), width / 2, 30);
    top = 48;
  }

  const { type, categories, series } = spec;
  const legend = type === "pie" ? categories : series.length > 1 ? series.map((s) => s.name) : [];
  const legendH = legend.length ? 26 : 0;
  if (legend.length) {
    const each = Math.min(150, (width - 32) / legend.length);
    const start = (width - each * legend.length) / 2;
    ctx.font = `400 11px ${fontFace}`;
    ctx.textAlign = "left";
    legend.forEach((name, i) => {
      const x = start + i * each;
      ctx.fillStyle = colour(i);
      ctx.fillRect(x, h - 20, 10, 10);
      ctx.fillStyle = ink;
      ctx.fillText(short(name, Math.max(6, Math.floor(each / 7))), x + 15, h - 11);
    });
  }

  if (type === "pie") {
    const values = series[0]?.values ?? [];
    const total = values.reduce((a, b) => a + b, 0);
    if (!(total > 0)) throw new Error("a pie chart needs at least one value above zero");
    const cx = width / 2;
    const cy = top + (h - top - legendH - 12) / 2;
    const r = Math.max(1, Math.min(width / 2 - 24, (h - top - legendH - 12) / 2 - 4));
    let angle = -Math.PI / 2;
    values.forEach((v, i) => {
      if (v <= 0) return;
      const sweep = (v / total) * Math.PI * 2;
      ctx.beginPath();
      if (sweep >= Math.PI * 2 - 1e-9) {
        ctx.arc(cx, cy, r, 0, Math.PI * 2);
        ctx.fillStyle = colour(i);
        ctx.fill();
      } else {
        ctx.moveTo(cx, cy);
        ctx.arc(cx, cy, r, angle, angle + sweep);
        ctx.closePath();
        ctx.fillStyle = colour(i);
        ctx.fill();
        ctx.strokeStyle = paper;
        ctx.lineWidth = 1.5;
        ctx.stroke();
      }
      if (v / total >= 0.06) {
        const mid = angle + sweep / 2;
        ctx.fillStyle = contrastInk(colour(i));
        ctx.font = `600 12px ${fontFace}`;
        ctx.textAlign = "center";
        ctx.fillText(`${Math.round((v / total) * 100)}%`, cx + r * 0.62 * Math.cos(mid), cy + r * 0.62 * Math.sin(mid) + 4);
      }
      angle += sweep;
    });
    return canvas.toDataURL("image/png").replace(/^data:image\/png;base64,/, "");
  }

  const all = series.flatMap((s) => s.values ?? []);
  if (!all.length) throw new Error("chart series contains no values");
  const lo = type === "line" ? Math.min(...all) : Math.min(0, ...all);
  const hi = type === "line" ? Math.max(...all) : Math.max(0, ...all);
  const ticks = niceTicks(lo, hi);
  const [min, max] = [ticks[0], ticks[ticks.length - 1]];
  const { horizontal, showLabels, plot, catLabelOffset } = plotGeometry({ type, categories, series, width, height: h, top, legendH, ticks });
  const scaleV = (v) => (v - min) / (max - min);
  const { grid, zero: zeroStroke, muted } = gridColours(paper);

  ctx.font = `400 11px ${fontFace}`;
  ctx.lineWidth = 1;
  for (const t of ticks) {
    ctx.strokeStyle = t === 0 ? zeroStroke : grid;
    ctx.beginPath();
    if (horizontal) {
      const x = plot.x + scaleV(t) * plot.w;
      ctx.moveTo(x, plot.y);
      ctx.lineTo(x, plot.y + plot.h);
      ctx.stroke();
      ctx.fillStyle = muted;
      ctx.textAlign = "center";
      ctx.fillText(compact(t), x, plot.y + plot.h + 16);
    } else {
      const y = plot.y + plot.h - scaleV(t) * plot.h;
      ctx.moveTo(plot.x, y);
      ctx.lineTo(plot.x + plot.w, y);
      ctx.stroke();
      ctx.fillStyle = muted;
      ctx.textAlign = "right";
      ctx.fillText(compact(t), plot.x - 8, y + 4);
    }
  }

  const band = (horizontal ? plot.h : plot.w) / categories.length;
  const labelLimit = horizontal ? 20 : Math.max(4, Math.floor(band / 6.5));
  ctx.fillStyle = ink;
  categories.forEach((name, i) => {
    if (horizontal) {
      ctx.textAlign = "right";
      ctx.fillText(short(name, labelLimit), plot.x - 8, plot.y + band * (i + 0.5) + 4);
    } else {
      ctx.textAlign = "center";
      ctx.fillText(short(name, labelLimit), plot.x + band * (i + 0.5), plot.y + plot.h + catLabelOffset);
    }
  });

  if (type === "line") {
    series.forEach((s, si) => {
      const pts = s.values.map((v, i) => [plot.x + band * (i + 0.5), plot.y + plot.h - scaleV(v) * plot.h]);
      ctx.strokeStyle = colour(si);
      ctx.lineWidth = 2.5;
      ctx.lineJoin = "round";
      ctx.lineCap = "round";
      ctx.beginPath();
      pts.forEach(([x, y], idx) => (idx === 0 ? ctx.moveTo(x, y) : ctx.lineTo(x, y)));
      ctx.stroke();
      for (const [x, y] of pts) {
        ctx.beginPath();
        ctx.arc(x, y, 3.5, 0, Math.PI * 2);
        ctx.fillStyle = paper;
        ctx.fill();
        ctx.lineWidth = 2;
        ctx.stroke();
      }
    });
  } else {
    const group = band * 0.72;
    const each = group / series.length;
    const zero = scaleV(0);
    series.forEach((s, si) => {
      ctx.fillStyle = colour(si);
      s.values.forEach((v, i) => {
        const offset = band * i + (band - group) / 2 + each * si;
        const length = Math.abs(scaleV(v) - zero);
        if (horizontal) {
          const x = plot.x + Math.min(zero, scaleV(v)) * plot.w;
          ctx.fillRect(x, plot.y + offset, length * plot.w, Math.max(1, each - 2));
        } else {
          const y = plot.y + plot.h - Math.max(zero, scaleV(v)) * plot.h;
          ctx.fillRect(plot.x + offset, y, Math.max(1, each - 2), length * plot.h);
        }
      });
    });
    if (showLabels) {
      ctx.fillStyle = ink;
      series[0].values.forEach((v, i) => {
        if (horizontal) {
          const endX = plot.x + scaleV(v) * plot.w;
          ctx.textAlign = v < 0 ? "right" : "left";
          ctx.fillText(compact(v), v < 0 ? endX - 5 : endX + 5, plot.y + band * (i + 0.5) + 4);
        } else {
          const endY = plot.y + plot.h - scaleV(v) * plot.h;
          ctx.textAlign = "center";
          ctx.fillText(compact(v), plot.x + band * (i + 0.5), v < 0 ? endY + 13 : endY - 5);
        }
      });
    }
  }
  return canvas.toDataURL("image/png").replace(/^data:image\/png;base64,/, "");
}
