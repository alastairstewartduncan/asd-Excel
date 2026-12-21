// Charts: drawn as SVG from a range on the sheet, floating over the grid (move, resize, edit).
import { normRange, parseRange, rangeAddr, type Range } from "../engine/address";
import { formatValue } from "../engine/format";
import { isErr } from "../engine/values";
import { uid, type Chart, type ChartType, type Sheet } from "../engine/workbook";
import { S, curRange } from "../state";
import { h, icon, openDialog, toast } from "../ui/dom";
import { colX, getView, gridHooks, hostEl, rowY, type View } from "../grid/grid";
import { currentRegion } from "../grid/select";

export const PALETTE = ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47", "#264478", "#9e480e", "#636363", "#997300"];

export const CHART_TYPES: { type: ChartType; label: string; icon: string }[] = [
  { type: "column", label: "Column", icon: "ChartColumn" },
  { type: "bar", label: "Bar", icon: "ChartBar" },
  { type: "line", label: "Line", icon: "ChartLine" },
  { type: "area", label: "Area", icon: "ChartArea" },
  { type: "pie", label: "Pie", icon: "ChartPie" },
  { type: "doughnut", label: "Doughnut", icon: "Donut" },
  { type: "scatter", label: "Scatter", icon: "ChartScatter" },
];

interface Series {
  name: string;
  values: (number | null)[];
  fmt?: string;
}

interface ChartData {
  categories: string[];
  xs?: (number | null)[];
  series: Series[];
}

/** Reads categories and series from the chart's range. */
export function chartData(sh: Sheet, c: Chart): ChartData {
  const r = parseRange(c.range);
  if (!r) return { categories: [], series: [] };
  const wb = S.wb;
  const used = wb.used(sh);
  const rr: Range = { r1: r.r1, c1: r.c1, r2: Math.min(r.r2, Math.max(r.r1, used.rows - 1)), c2: Math.min(r.c2, Math.max(r.c1, used.cols - 1)) };
  const get = (row: number, col: number) => wb.value(sh, row, col);
  const fmtOf = (row: number, col: number) => wb.getCell(sh, row, col)?.s?.numFmt;
  // Transpose so "lines" always run down the rows.
  const rows = rr.r2 - rr.r1 + 1;
  const cols = rr.c2 - rr.c1 + 1;
  const at = (i: number, j: number) => (c.seriesInColumns ? get(rr.r1 + i, rr.c1 + j) : get(rr.r1 + j, rr.c1 + i));
  const fmtAt = (i: number, j: number) => (c.seriesInColumns ? fmtOf(rr.r1 + i, rr.c1 + j) : fmtOf(rr.r1 + j, rr.c1 + i));
  const n = c.seriesInColumns ? rows : cols; // points
  const m = c.seriesInColumns ? cols : rows; // series (+ category column)
  const isText = (v: unknown) => typeof v === "string";
  // A header line when the first point of the value columns is text.
  let hasHeader = false;
  for (let j = 0; j < m; j++) if (isText(at(0, j)) && j > 0) hasHeader = true;
  if (m === 1 && isText(at(0, 0))) hasHeader = true;
  // A category column when the first column holds text (or dates), or there are several columns and it's not numeric data.
  const firstColText = Array.from({ length: n - (hasHeader ? 1 : 0) }, (_, i) => at(i + (hasHeader ? 1 : 0), 0)).some(isText);
  const firstColDate = /d|y/.test(fmtAt(hasHeader ? 1 : 0, 0) ?? "") && !/0\.0/.test(fmtAt(hasHeader ? 1 : 0, 0) ?? "");
  const hasCats = m > 1 && (firstColText || firstColDate || (c.type === "scatter"));
  const start = hasHeader ? 1 : 0;
  const categories: string[] = [];
  for (let i = start; i < n; i++) {
    const v = hasCats ? at(i, 0) : null;
    categories.push(hasCats ? formatValue(v, fmtAt(i, 0)).text : String(i - start + 1));
  }
  const series: Series[] = [];
  for (let j = hasCats ? 1 : 0; j < m; j++) {
    const name = hasHeader ? formatValue(at(0, j), undefined).text || `Series ${series.length + 1}` : `Series ${series.length + 1}`;
    const values: (number | null)[] = [];
    for (let i = start; i < n; i++) {
      const v = at(i, j);
      values.push(typeof v === "number" ? v : null);
    }
    series.push({ name, values, fmt: fmtAt(start, j) });
  }
  const xs = c.type === "scatter" && hasCats ? Array.from({ length: n - start }, (_, i) => { const v = at(i + start, 0); return typeof v === "number" ? v : null; }) : undefined;
  return { categories, series, xs };
}

function niceTicks(min: number, max: number, count = 5) {
  if (min === max) {
    if (min === 0) return { lo: 0, hi: 1, step: 0.2 };
    const pad = Math.abs(min) * 0.1;
    min -= pad;
    max += pad;
  }
  const span = max - min;
  const raw = span / count;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const norm = raw / mag;
  const step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10) * mag;
  return { lo: Math.floor(min / step) * step, hi: Math.ceil(max / step) * step, step };
}

function shortNum(v: number, fmt?: string) {
  if (fmt && fmt !== "General" && !/[dmyhs]/.test(fmt.replace(/"[^"]*"/g, ""))) {
    const t = formatValue(v, fmt.split(";")[0]).text;
    if (t.length <= 9) return t;
  }
  const a = Math.abs(v);
  if (a >= 1e9) return `${+(v / 1e9).toFixed(1)}B`;
  if (a >= 1e6) return `${+(v / 1e6).toFixed(1)}M`;
  if (a >= 1e4) return `${+(v / 1e3).toFixed(1)}K`;
  return String(+v.toPrecision(6));
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** SVG markup for a chart. */
export function chartSvg(sh: Sheet, c: Chart, w = c.w, hgt = c.h): string {
  const d = chartData(sh, c);
  const dark = document.body.classList.contains("dark") && !document.body.classList.contains("printing");
  const fg = dark ? "#ddd" : "#404040";
  const gridC = dark ? "#3c3c3c" : "#d9d9d9";
  const bg = dark ? "#262626" : "#ffffff";
  const colors = c.colors?.length ? c.colors : PALETTE;
  const font = `font-family="Segoe UI, Aptos, Arial, sans-serif"`;
  let out = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${hgt}" viewBox="0 0 ${w} ${hgt}" ${font}>`;
  out += `<rect width="${w}" height="${hgt}" fill="${bg}"/>`;
  const titleH = c.title ? 30 : 10;
  if (c.title) out += `<text x="${w / 2}" y="22" text-anchor="middle" font-size="15" fill="${fg}">${esc(c.title)}</text>`;
  if (!d.series.length || d.series.every((s) => s.values.every((v) => v === null))) {
    out += `<text x="${w / 2}" y="${hgt / 2}" text-anchor="middle" font-size="12" fill="#999">No numbers to chart in ${esc(c.range)}</text></svg>`;
    return out;
  }
  const pie = c.type === "pie" || c.type === "doughnut";
  const legendItems = pie ? d.categories : d.series.map((s) => s.name);
  const showLegend = c.legend && legendItems.length > 0 && (pie || d.series.length > 1 || true);
  const legendH = showLegend ? (legendItems.reduce((a, s) => a + Math.min(140, Math.min(22, s.length) * 6.4) + 22, 0) > w - 16 ? 40 : 24) : 0;
  const plot = { x: 12, y: titleH + 6, w: w - 24, h: hgt - titleH - 12 - legendH };

  if (pie) {
    const vals = d.series[0].values.map((v) => Math.max(0, v ?? 0));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = plot.x + plot.w / 2;
    const cy = plot.y + plot.h / 2;
    const rad = Math.max(10, Math.min(plot.w, plot.h) / 2 - 6);
    const inner = c.type === "doughnut" ? rad * 0.55 : 0;
    let a0 = -Math.PI / 2;
    vals.forEach((v, i) => {
      const a1 = a0 + (v / total) * Math.PI * 2;
      const large = a1 - a0 > Math.PI ? 1 : 0;
      const p = (a: number, r: number) => `${cx + r * Math.cos(a)},${cy + r * Math.sin(a)}`;
      const col = colors[i % colors.length];
      if (v / total >= 0.9999) {
        out += `<circle cx="${cx}" cy="${cy}" r="${rad}" fill="${col}"/>`;
        if (inner) out += `<circle cx="${cx}" cy="${cy}" r="${inner}" fill="${bg}"/>`;
      } else if (v > 0) {
        out += inner
          ? `<path d="M${p(a0, rad)} A${rad},${rad} 0 ${large} 1 ${p(a1, rad)} L${p(a1, inner)} A${inner},${inner} 0 ${large} 0 ${p(a0, inner)} Z" fill="${col}" stroke="${bg}" stroke-width="1.5"/>`
          : `<path d="M${cx},${cy} L${p(a0, rad)} A${rad},${rad} 0 ${large} 1 ${p(a1, rad)} Z" fill="${col}" stroke="${bg}" stroke-width="1.5"/>`;
        const mid = (a0 + a1) / 2;
        const pct = Math.round((v / total) * 100);
        if (pct >= 4) {
          const lr = inner ? (rad + inner) / 2 : rad * 0.65;
          out += `<text x="${cx + lr * Math.cos(mid)}" y="${cy + lr * Math.sin(mid) + 4}" text-anchor="middle" font-size="11" fill="#fff">${pct}%</text>`;
        }
      }
      a0 = a1;
    });
  } else {
    // Axes
    const all = d.series.flatMap((s) => s.values).filter((v): v is number => v !== null);
    const stacked = !!c.stacked && (c.type === "column" || c.type === "bar" || c.type === "area");
    let min = Math.min(0, ...all);
    let max = Math.max(0, ...all);
    if (stacked) {
      const sums = d.categories.map((_, i) => d.series.reduce((a, s) => a + Math.max(0, s.values[i] ?? 0), 0));
      const negs = d.categories.map((_, i) => d.series.reduce((a, s) => a + Math.min(0, s.values[i] ?? 0), 0));
      max = Math.max(0, ...sums);
      min = Math.min(0, ...negs);
    }
    if ((c.type === "line" || c.type === "scatter") && all.length && Math.min(...all) > 0 && Math.min(...all) > (Math.max(...all) - Math.min(...all)) * 2) {
      min = Math.min(...all);
    }
    const t = niceTicks(min, max);
    const horizontal = c.type === "bar";
    const fmt = d.series[0]?.fmt;
    const labelW = horizontal ? Math.min(120, Math.max(30, ...d.categories.map((s) => s.length * 6.2))) : Math.max(28, ...[t.lo, t.hi].map((v) => shortNum(v, fmt).length * 6.5)) + 6;
    const area = { x: plot.x + labelW, y: plot.y + 4, w: plot.w - labelW - 6, h: plot.h - 24 };
    const valPos = (v: number) => (horizontal ? area.x + ((v - t.lo) / (t.hi - t.lo)) * area.w : area.y + area.h - ((v - t.lo) / (t.hi - t.lo)) * area.h);
    for (let v = t.lo; v <= t.hi + t.step / 2; v += t.step) {
      const p = valPos(v);
      if (horizontal) {
        out += `<line x1="${p}" y1="${area.y}" x2="${p}" y2="${area.y + area.h}" stroke="${gridC}"/>`;
        out += `<text x="${p}" y="${area.y + area.h + 15}" text-anchor="middle" font-size="10.5" fill="${fg}">${esc(shortNum(v, fmt))}</text>`;
      } else {
        out += `<line x1="${area.x}" y1="${p}" x2="${area.x + area.w}" y2="${p}" stroke="${gridC}"/>`;
        out += `<text x="${area.x - 5}" y="${p + 4}" text-anchor="end" font-size="10.5" fill="${fg}">${esc(shortNum(v, fmt))}</text>`;
      }
    }
    const n = d.categories.length;
    if (c.type === "scatter") {
      const xs = d.xs ?? d.categories.map((_, i) => i + 1);
      const xv = xs.filter((v): v is number => v !== null);
      const tx = niceTicks(Math.min(...xv), Math.max(...xv));
      const xPos = (v: number) => area.x + ((v - tx.lo) / (tx.hi - tx.lo)) * area.w;
      for (let v = tx.lo; v <= tx.hi + tx.step / 2; v += tx.step) {
        out += `<text x="${xPos(v)}" y="${area.y + area.h + 15}" text-anchor="middle" font-size="10.5" fill="${fg}">${esc(shortNum(v))}</text>`;
      }
      d.series.forEach((s, si) => {
        const col = colors[si % colors.length];
        s.values.forEach((v, i) => {
          const x = xs[i];
          if (v === null || x === null) return;
          out += `<circle cx="${xPos(x)}" cy="${valPos(v)}" r="4" fill="${col}"/>`;
        });
      });
    } else {
      const band = (horizontal ? area.h : area.w) / Math.max(1, n);
      // Category labels (thinned out when crowded)
      const every = Math.max(1, Math.ceil((n * (horizontal ? 14 : 50)) / (horizontal ? area.h : area.w)));
      d.categories.forEach((cat, i) => {
        if (i % every) return;
        const mid = (horizontal ? area.y : area.x) + band * (i + 0.5);
        const label = cat.length > 14 ? cat.slice(0, 13) + "…" : cat;
        out += horizontal
          ? `<text x="${area.x - 5}" y="${mid + 4}" text-anchor="end" font-size="10.5" fill="${fg}">${esc(label)}</text>`
          : `<text x="${mid}" y="${area.y + area.h + 15}" text-anchor="middle" font-size="10.5" fill="${fg}">${esc(label)}</text>`;
      });
      const zero = valPos(Math.max(t.lo, Math.min(t.hi, 0)));
      if (c.type === "column" || c.type === "bar") {
        const k = d.series.length;
        const groupW = band * 0.7;
        const barW = stacked ? groupW : groupW / k;
        const pos = new Array(n).fill(0);
        const neg = new Array(n).fill(0);
        d.series.forEach((s, si) => {
          const col = colors[si % colors.length];
          s.values.forEach((v, i) => {
            if (v === null) return;
            const start = (horizontal ? area.y : area.x) + band * i + (band - groupW) / 2 + (stacked ? 0 : barW * si);
            let a: number, b: number;
            if (stacked) {
              const base = v >= 0 ? pos[i] : neg[i];
              a = valPos(base);
              b = valPos(base + v);
              if (v >= 0) pos[i] += v;
              else neg[i] += v;
            } else {
              a = zero;
              b = valPos(v);
            }
            const lo = Math.min(a, b);
            const len = Math.abs(b - a);
            out += horizontal
              ? `<rect x="${lo}" y="${start}" width="${len}" height="${barW}" fill="${col}"/>`
              : `<rect x="${start}" y="${lo}" width="${barW}" height="${len}" fill="${col}"/>`;
          });
        });
      } else {
        const base = new Array(n).fill(0);
        d.series.forEach((s, si) => {
          const col = colors[si % colors.length];
          const pts: [number, number][] = [];
          s.values.forEach((v, i) => {
            if (v === null) return;
            const val = stacked ? (base[i] += v) : v;
            pts.push([area.x + band * (i + 0.5), valPos(val)]);
          });
          if (!pts.length) return;
          const path = pts.map((p, i) => `${i ? "L" : "M"}${p[0]},${p[1]}`).join(" ");
          if (c.type === "area") {
            out += `<path d="${path} L${pts[pts.length - 1][0]},${zero} L${pts[0][0]},${zero} Z" fill="${col}" fill-opacity="0.55" stroke="${col}" stroke-width="1.5"/>`;
          } else {
            out += `<path d="${path}" fill="none" stroke="${col}" stroke-width="2.25" stroke-linejoin="round"/>`;
            if (pts.length <= 40) pts.forEach((p) => (out += `<circle cx="${p[0]}" cy="${p[1]}" r="3" fill="${col}"/>`));
          }
        });
      }
      out += horizontal
        ? `<line x1="${zero}" y1="${area.y}" x2="${zero}" y2="${area.y + area.h}" stroke="${fg}" stroke-opacity=".5"/>`
        : `<line x1="${area.x}" y1="${zero}" x2="${area.x + area.w}" y2="${zero}" stroke="${fg}" stroke-opacity=".5"/>`;
    }
  }
  // Legend (wraps onto a second row when there are many items)
  if (showLegend) {
    const items = legendItems.slice(0, 16);
    const widths = items.map((s) => Math.min(140, Math.min(22, s.length) * 6.4) + 22);
    const lines: number[][] = [[]];
    let lineW = 0;
    items.forEach((_, i) => {
      if (lineW + widths[i] > w - 16 && lines[lines.length - 1].length) {
        lines.push([]);
        lineW = 0;
      }
      lines[lines.length - 1].push(i);
      lineW += widths[i];
    });
    const shown = lines.slice(0, 2);
    shown.forEach((line, li) => {
      const total = line.reduce((a, i) => a + widths[i], 0);
      let x = Math.max(8, (w - total) / 2);
      const y = hgt - 12 - (shown.length - 1 - li) * 16;
      for (const i of line) {
        const s = items[i];
        out += `<rect x="${x}" y="${y - 8}" width="10" height="10" fill="${colors[i % colors.length]}"/>`;
        out += `<text x="${x + 14}" y="${y + 1}" font-size="11" fill="${fg}">${esc(s.length > 22 ? s.slice(0, 21) + "…" : s)}</text>`;
        x += widths[i];
      }
    });
  }
  return out + "</svg>";
}

export function chartSvgElement(sh: Sheet, c: Chart): HTMLElement {
  const div = h("div", { class: "print-chart" });
  div.innerHTML = chartSvg(sh, c);
  return div;
}

// ---------- overlay on the grid ----------

let layer: HTMLElement;
let selectedId: string | null = null;
const els = new Map<string, HTMLElement>();
let lastSvg = new Map<string, string>();

export function initCharts(host: HTMLElement) {
  layer = h("div", { class: "chart-layer" });
  host.append(layer);
  const prev = gridHooks.afterDraw;
  gridHooks.afterDraw = (v) => {
    prev(v);
    renderCharts(v);
  };
  document.addEventListener("mousedown", (e) => {
    if (selectedId && !(e.target as HTMLElement).closest(".chart-box, .popup, .overlay")) selectChart(null);
  }, true);
  document.addEventListener("keydown", (e) => {
    if (!selectedId || document.querySelector(".overlay") || document.body.classList.contains("editing")) return;
    if (e.key === "Delete" || e.key === "Backspace") {
      e.preventDefault();
      e.stopPropagation();
      deleteChart(selectedId);
    } else if (e.key === "Escape") selectChart(null);
  }, true);
}

export function selectedChart(): string | null {
  return selectedId;
}

function selectChart(id: string | null) {
  selectedId = id;
  els.forEach((el, k) => el.classList.toggle("selected", k === id));
  document.body.classList.toggle("chart-selected", !!id);
}

function renderCharts(v: View) {
  if (!layer) return;
  const sh = S.wb.sheet;
  const z = S.zoom;
  const seen = new Set<string>();
  layer.style.left = `${v.hdrW}px`;
  layer.style.top = `${v.hdrH}px`;
  for (const c of sh.charts) {
    seen.add(c.id);
    let el = els.get(c.id);
    if (!el) {
      el = makeBox(c.id);
      els.set(c.id, el);
      layer.append(el);
    }
    el.style.left = `${c.x * z - v.scrollX}px`;
    el.style.top = `${c.y * z - v.scrollY}px`;
    el.style.width = `${c.w * z}px`;
    el.style.height = `${c.h * z}px`;
    const svg = chartSvg(sh, c);
    const body = el.querySelector(".chart-body") as HTMLElement;
    if (lastSvg.get(c.id) !== svg) {
      body.innerHTML = svg;
      lastSvg.set(c.id, svg);
    }
    const svgEl = body.querySelector("svg");
    if (svgEl) {
      svgEl.setAttribute("width", String(c.w * z));
      svgEl.setAttribute("height", String(c.h * z));
    }
    el.classList.toggle("selected", c.id === selectedId);
  }
  for (const [id, el] of els) {
    if (!seen.has(id)) {
      el.remove();
      els.delete(id);
      lastSvg.delete(id);
    }
  }
}

function findChart(id: string) {
  return S.wb.sheet.charts.find((c) => c.id === id);
}

function makeBox(id: string): HTMLElement {
  const body = h("div", { class: "chart-body" });
  const handle = h("div", { class: "chart-resize", title: "Drag to resize" });
  const tools = h("div", { class: "chart-tools" },
    h("button", { class: "icon-btn", title: "Edit chart", onclick: () => editChartDialog(id) }, icon("Pencil", 14)),
    h("button", { class: "icon-btn", title: "Delete chart", onclick: () => deleteChart(id) }, icon("Trash2", 14)));
  const el = h("div", { class: "chart-box", "data-chart": id }, body, handle, tools);
  el.addEventListener("dblclick", () => editChartDialog(id));
  el.addEventListener("contextmenu", (e) => {
    e.preventDefault();
    selectChart(id);
    import("../ui/dom").then((m) => m.popupMenu(el, [
      { label: "Edit chart…", icon: "Pencil", run: () => editChartDialog(id) },
      { label: "Select data range", icon: "SquareDashed", run: () => { const c = findChart(id); const r = c && parseRange(c.range); if (r) import("../grid/select").then((s) => s.selectRange(r)); } },
      { label: "Copy as picture", icon: "Image", run: () => copyChartImage(id) },
      "sep",
      { label: "Delete chart", icon: "Trash2", run: () => deleteChart(id) },
    ]));
  });
  const drag = (e: MouseEvent, mode: "move" | "resize") => {
    if (e.button !== 0 || (e.target as HTMLElement).closest("button")) return;
    e.preventDefault();
    e.stopPropagation();
    selectChart(id);
    const c = findChart(id);
    if (!c) return;
    const start = { x: e.clientX, y: e.clientY, cx: c.x, cy: c.y, cw: c.w, ch: c.h };
    let moved = false;
    const onMove = (ev: MouseEvent) => {
      const dx = (ev.clientX - start.x) / S.zoom;
      const dy = (ev.clientY - start.y) / S.zoom;
      if (Math.abs(dx) + Math.abs(dy) > 2) moved = true;
      if (mode === "move") {
        el.style.transform = `translate(${dx * S.zoom}px, ${dy * S.zoom}px)`;
      } else {
        el.style.width = `${Math.max(160, start.cw + dx) * S.zoom}px`;
        el.style.height = `${Math.max(120, start.ch + dy) * S.zoom}px`;
      }
    };
    const onUp = (ev: MouseEvent) => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      window.removeEventListener("pointercancel", onUp);
      el.style.transform = "";
      if (!moved) return;
      const dx = (ev.clientX - start.x) / S.zoom;
      const dy = (ev.clientY - start.y) / S.zoom;
      S.wb.transact(mode === "move" ? "Move Chart" : "Resize Chart", () => {
        const cc = findChart(id)!;
        if (mode === "move") {
          cc.x = Math.max(0, Math.round(start.cx + dx));
          cc.y = Math.max(0, Math.round(start.cy + dy));
        } else {
          cc.w = Math.max(160, Math.round(start.cw + dx));
          cc.h = Math.max(120, Math.round(start.ch + dy));
        }
      });
    };
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp);
    window.addEventListener("pointercancel", onUp);
  };
  // Pointer events, so charts move and resize with a finger as well as a mouse.
  el.addEventListener("pointerdown", (e) => drag(e, "move"));
  handle.addEventListener("pointerdown", (e) => drag(e, "resize"));
  return el;
}

function deleteChart(id: string) {
  S.wb.transact("Delete Chart", () => {
    S.wb.sheet.charts = S.wb.sheet.charts.filter((c) => c.id !== id);
  });
  selectChart(null);
}

async function copyChartImage(id: string) {
  const c = findChart(id);
  if (!c) return;
  const svg = chartSvg(S.wb.sheet, c);
  const img = new Image();
  img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
  await img.decode();
  const canvas = document.createElement("canvas");
  canvas.width = c.w * 2;
  canvas.height = c.h * 2;
  const ctx = canvas.getContext("2d")!;
  ctx.scale(2, 2);
  ctx.drawImage(img, 0, 0);
  canvas.toBlob((blob) => {
    if (blob) navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]).then(() => toast("Chart copied as a picture"), () => toast("Couldn't copy the chart"));
  });
}

/** Where a new chart goes: just right of the table, at the top of the visible area. */
function placeFor(r0: Range) {
  const region = currentRegion(r0.r1, r0.c1);
  const r = region ? { ...r0, c2: Math.max(r0.c2, region.c2) } : r0;
  const v = getView();
  const x = (colX(v, r.c2 + 1) - v.hdrW + v.scrollX) / S.zoom + 16;
  const y = Math.max((rowY(v, r.r1) - v.hdrH + v.scrollY) / S.zoom, v.scrollY / S.zoom + 10);
  return { x: Math.round(x), y: Math.round(y) };
}

function sourceRange(): Range | null {
  const r = normRange(curRange());
  if (r.r1 !== r.r2 || r.c1 !== r.c2) {
    const used = S.wb.used(S.wb.sheet);
    return { r1: r.r1, c1: r.c1, r2: Math.min(r.r2, used.rows - 1), c2: Math.min(r.c2, used.cols - 1) };
  }
  return currentRegion(r.r1, r.c1);
}

export function insertChart(type: ChartType, opts: Partial<Chart> = {}) {
  const r = opts.range ? parseRange(opts.range) : sourceRange();
  if (!r) return toast("Select the data to chart first (including the headings).");
  const rows = r.r2 - r.r1 + 1;
  const cols = r.c2 - r.c1 + 1;
  const pos = placeFor(r);
  const chart: Chart = {
    id: uid("ch"),
    type,
    range: rangeAddr(r),
    title: opts.title ?? guessTitle(r),
    x: opts.x ?? pos.x,
    y: opts.y ?? pos.y,
    w: opts.w ?? 480,
    h: opts.h ?? 290,
    legend: opts.legend ?? true,
    // Excel's rule: series follow the longer side.
    seriesInColumns: opts.seriesInColumns ?? rows >= cols,
    stacked: opts.stacked,
  };
  S.wb.transact("Insert Chart", () => S.wb.sheet.charts.push(chart));
  setTimeout(() => {
    selectChart(chart.id);
    const el = els.get(chart.id);
    el?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, 50);
  return chart;
}

function guessTitle(r: Range) {
  const v = S.wb.value(S.wb.sheet, r.r1, r.c2);
  if (r.c2 > r.c1 && r.c2 - r.c1 === 1 && typeof v === "string") return v;
  const above = r.r1 > 0 ? S.wb.value(S.wb.sheet, r.r1 - 1, r.c1) : null;
  if (typeof above === "string" && !isErr(above)) return above;
  return "Chart Title";
}

export function insertChartDialog() {
  const r = sourceRange();
  chartDialog(null, r ? rangeAddr(r) : "");
}

function editChartDialog(id: string) {
  const c = findChart(id);
  if (c) chartDialog(c, c.range);
}

function chartDialog(existing: Chart | null, range: string) {
  let type: ChartType = existing?.type ?? "column";
  const preview = h("div", { class: "chart-preview" });
  const title = h("input", { class: "input", value: existing?.title ?? "" , placeholder: "Chart title" }) as HTMLInputElement;
  const rangeIn = h("input", { class: "input", value: range, placeholder: "e.g. A1:C12" }) as HTMLInputElement;
  const legend = h("input", { type: "checkbox", checked: existing?.legend ?? true }) as HTMLInputElement;
  const stacked = h("input", { type: "checkbox", checked: !!existing?.stacked }) as HTMLInputElement;
  const byCols = h("select", { class: "input" }, h("option", { value: "cols" }, "Series in columns"), h("option", { value: "rows" }, "Series in rows")) as HTMLSelectElement;
  const r0 = parseRange(range);
  byCols.value = existing ? (existing.seriesInColumns ? "cols" : "rows") : r0 && r0.c2 - r0.c1 > r0.r2 - r0.r1 ? "rows" : "cols";
  if (!existing && r0) title.value = guessTitle(r0);
  const types = h("div", { class: "chart-types" }, ...CHART_TYPES.map((t) => h("button", { class: "chart-type" + (t.type === type ? " active" : ""), "data-type": t.type, onclick: () => { type = t.type; types.querySelectorAll(".chart-type").forEach((b) => b.classList.toggle("active", (b as HTMLElement).dataset.type === type)); update(); } }, icon(t.icon, 22), h("span", {}, t.label))));
  const draft = (): Chart => ({
    id: existing?.id ?? "preview", type, range: rangeIn.value.trim().replace(/\$/g, ""), title: title.value, x: 0, y: 0, w: 440, h: 250,
    legend: legend.checked, seriesInColumns: byCols.value === "cols", stacked: stacked.checked,
  });
  const update = () => {
    preview.innerHTML = parseRange(rangeIn.value) ? chartSvg(S.wb.sheet, draft(), 440, 250) : `<div class="muted" style="padding:40px;text-align:center">Type a range such as A1:C12</div>`;
  };
  [title, rangeIn].forEach((i) => i.addEventListener("input", update));
  [legend, stacked, byCols].forEach((i) => i.addEventListener("change", update));
  update();
  const d = openDialog(existing ? "Edit Chart" : "Insert Chart", [
    types,
    h("div", { class: "grid2" },
      h("label", { class: "field" }, h("span", {}, "Data range"), rangeIn),
      h("label", { class: "field" }, h("span", {}, "Title"), title)),
    h("div", { class: "row gap" }, byCols, h("label", { class: "check" }, legend, " Legend"), h("label", { class: "check" }, stacked, " Stacked")),
    preview,
  ], [{ label: "Cancel", value: "cancel" }, { label: existing ? "Save" : "Insert", value: "ok", primary: true }], {
    width: 520,
    onButton: (v) => {
      if (v === "ok" && !parseRange(rangeIn.value.trim().replace(/\$/g, ""))) {
        toast("Type a data range such as A1:C12.");
        return false;
      }
    },
  });
  d.result.then((v) => {
    if (v !== "ok") return;
    const dr = draft();
    if (existing) {
      S.wb.transact("Edit Chart", () => {
        const c = findChart(existing.id);
        if (c) Object.assign(c, { type: dr.type, range: dr.range, title: dr.title, legend: dr.legend, seriesInColumns: dr.seriesInColumns, stacked: dr.stacked });
      });
    } else insertChart(dr.type, { range: dr.range, title: dr.title, legend: dr.legend, seriesInColumns: dr.seriesInColumns, stacked: dr.stacked });
  });
}

export function hostReady() {
  return !!hostEl();
}
