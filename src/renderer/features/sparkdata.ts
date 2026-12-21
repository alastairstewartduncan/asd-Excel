// Works out the shape of a sparkline (a tiny chart in a cell) from its numbers.
import { parseRefText, type Sheet, type Sparkline, type Workbook } from "../engine/workbook";

export interface SparkMarks {
  line: { x: number; y: number; move: boolean }[];
  bars: { x: number; y: number; w: number; h: number; negative: boolean }[];
}

/** The numbers behind a sparkline, in order. Gaps are null. */
export function sparkValues(wb: Workbook, sheet: Sheet, s: Sparkline): (number | null)[] {
  const ref = parseRefText(s.range);
  const from = ref && (ref.sheet ? wb.sheetByName(ref.sheet) : sheet);
  if (!ref || !from) return [];
  const used = wb.used(from);
  const out: (number | null)[] = [];
  for (let r = ref.r1; r <= Math.min(ref.r2, Math.max(ref.r1, used.rows - 1)); r++) {
    for (let c = ref.c1; c <= Math.min(ref.c2, Math.max(ref.c1, used.cols - 1)); c++) {
      const v = wb.value(from, r, c);
      out.push(typeof v === "number" ? v : null);
    }
  }
  return out;
}

export function sparkPoints(wb: Workbook, sheet: Sheet, s: Sparkline, w: number, h: number): SparkMarks {
  const vals = sparkValues(wb, sheet, s);
  const out: SparkMarks = { line: [], bars: [] };
  let lo = Infinity, hi = -Infinity;
  for (const v of vals) if (v !== null) {
    lo = Math.min(lo, v);
    hi = Math.max(hi, v);
  }
  if (hi < lo || w <= 2 || h <= 2) return out;
  const n = vals.length;
  if (s.type === "line") {
    const span = hi - lo;
    let gap = true;
    vals.forEach((v, i) => {
      if (v === null) {
        gap = true;
        return;
      }
      out.line.push({ x: n > 1 ? (i / (n - 1)) * w : w / 2, y: span ? h - ((v - lo) / span) * h : h / 2, move: gap });
      gap = false;
    });
    return out;
  }
  const band = w / n;
  const bw = Math.max(1, band * 0.72);
  const top = Math.max(0, hi), bottom = Math.min(0, lo);
  vals.forEach((v, i) => {
    if (!v) return;
    const x = band * i + (band - bw) / 2;
    if (s.type === "winloss") {
      out.bars.push({ x, y: v > 0 ? 0 : h / 2, w: bw, h: h / 2 - 0.5, negative: v < 0 });
      return;
    }
    const y = (n1: number) => h - ((n1 - bottom) / (top - bottom)) * h;
    out.bars.push({ x, y: Math.min(y(v), y(0)), w: bw, h: Math.max(1, Math.abs(y(v) - y(0))), negative: v < 0 });
  });
  return out;
}

export function sparkSvg(wb: Workbook, sheet: Sheet, s: Sparkline, w: number, h: number): string {
  const m = sparkPoints(wb, sheet, s, w - 4, h - 4);
  const f = (n: number) => n.toFixed(1);
  const path = m.line.map((p) => `${p.move ? "M" : "L"}${f(p.x)} ${f(p.y)}`).join("");
  const bars = m.bars.map((b) => `<rect x="${f(b.x)}" y="${f(b.y)}" width="${f(b.w)}" height="${f(b.h)}" fill="${b.negative ? "#d13438" : s.color}"/>`).join("");
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="-2 -2 ${w} ${h}">${path ? `<path d="${path}" fill="none" stroke="${s.color}" stroke-width="1.4"/>` : ""}${bars}</svg>`;
}
