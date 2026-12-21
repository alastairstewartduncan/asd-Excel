// Conditional formatting: works out the extra style for a cell from the sheet's rules.
import { parseRange, inRange, type Range } from "../engine/address";
import { offsetFormula } from "../engine/parser";
import { iconCount, type CellIcon } from "./icons";
import type { CellStyle, CondRule, Sheet, Workbook } from "../engine/workbook";
import { CellError, Matrix, compareValues, toBool, isErr, parseNumberText, toNumber, type Value } from "../engine/values";

export interface CondResult {
  style?: CellStyle;
  bar?: { pct: number; color: string };
  scale?: string;
  icon?: CellIcon;
}

interface Stats {
  range: Range;
  nums: number[];
  min: number;
  max: number;
  avg: number;
  counts: Map<string, number>;
  /** Numbers in order, smallest first. */
  sorted: number[];
}

let statsCache = new WeakMap<CondRule, Stats>();
let cacheKey: unknown = null;

/** Call when the workbook changes so statistics are recalculated. */
export function resetCondCache() {
  statsCache = new WeakMap();
}

function stats(wb: Workbook, sheet: Sheet, rule: CondRule, range: Range): Stats {
  let s = statsCache.get(rule);
  if (s) return s;
  const nums: number[] = [];
  const counts = new Map<string, number>();
  const used = wb.used(sheet);
  for (let r = range.r1; r <= Math.min(range.r2, used.rows - 1); r++) {
    for (let c = range.c1; c <= Math.min(range.c2, used.cols - 1); c++) {
      const v = wb.value(sheet, r, c);
      if (typeof v === "number") nums.push(v);
      if (v !== null && !isErr(v)) {
        const k = typeof v === "string" ? v.toLowerCase() : String(v);
        counts.set(k, (counts.get(k) ?? 0) + 1);
      }
    }
  }
  s = {
    range,
    nums,
    min: nums.length ? nums.reduce((a, b) => Math.min(a, b)) : 0,
    max: nums.length ? nums.reduce((a, b) => Math.max(a, b)) : 0,
    avg: nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0,
    counts,
    sorted: [...nums].sort((a, b) => a - b),
  };
  statsCache.set(rule, s);
  return s;
}

function operand(wb: Workbook, sheet: Sheet, text: string, row: number, col: number): Value {
  const t = text.trim();
  if (t.startsWith("=")) {
    const v = wb.evaluate(t.slice(1), sheet, row, col);
    return v instanceof CellError || typeof v !== "object" || v === null ? (v as Value) : null;
  }
  const n = parseNumberText(t);
  return n ?? t;
}

function mix(a: string, b: string, t: number): string {
  const pa = [1, 3, 5].map((i) => parseInt(a.slice(i, i + 2), 16));
  const pb = [1, 3, 5].map((i) => parseInt(b.slice(i, i + 2), 16));
  return "#" + pa.map((x, i) => Math.round(x + (pb[i] - x) * t).toString(16).padStart(2, "0")).join("");
}

export function condFor(wb: Workbook, sheet: Sheet, row: number, col: number, v: Value): CondResult | null {
  if (!sheet.cond.length) return null;
  if (cacheKey !== wb) {
    cacheKey = wb;
    resetCondCache();
  }
  let out: CondResult | null = null;
  for (const rule of sheet.cond) {
    // A rule can cover several ranges, separated by spaces (or commas).
    const range = rule.range.split(/[ ,]+/).map((t) => parseRange(t.replace(/\$/g, ""))).find((r) => r && inRange(r, row, col));
    if (!range) continue;
    let hit = false;
    switch (rule.type) {
      case "cell": {
        if (v === null) break;
        const a = operand(wb, sheet, rule.a, row, col);
        const c = compareValues(v, a);
        if (rule.op === "between") {
          const b = operand(wb, sheet, rule.b ?? "", row, col);
          hit = c >= 0 && compareValues(v, b) <= 0;
        } else hit = rule.op === "gt" ? c > 0 : rule.op === "lt" ? c < 0 : rule.op === "ge" ? c >= 0 : rule.op === "le" ? c <= 0 : rule.op === "eq" ? c === 0 : c !== 0;
        break;
      }
      case "text": {
        if (typeof v !== "string") break;
        const s = v.toLowerCase();
        const a = rule.a.toLowerCase();
        hit = rule.op === "contains" ? s.includes(a) : rule.op === "begins" ? s.startsWith(a) : s.endsWith(a);
        break;
      }
      case "top":
      case "bottom": {
        if (typeof v !== "number") break;
        const st = stats(wb, sheet, rule, range);
        const size = st.sorted.length;
        const n = Math.min(size, rule.percent ? Math.max(1, Math.floor((size * rule.n) / 100)) : rule.n);
        const cut = st.sorted[rule.type === "top" ? size - n : n - 1];
        hit = cut !== undefined && (rule.type === "top" ? v >= cut : v <= cut);
        break;
      }
      case "aboveAvg":
      case "belowAvg": {
        if (typeof v !== "number") break;
        const st = stats(wb, sheet, rule, range);
        hit = rule.type === "aboveAvg" ? v > st.avg : v < st.avg;
        break;
      }
      case "duplicate":
      case "unique": {
        if (v === null || isErr(v)) break;
        const st = stats(wb, sheet, rule, range);
        const n = st.counts.get(typeof v === "string" ? v.toLowerCase() : String(v)) ?? 0;
        hit = rule.type === "duplicate" ? n > 1 : n === 1;
        break;
      }
      case "blank":
        hit = v === null || v === "";
        break;
      case "error":
        hit = isErr(v);
        break;
      case "formula": {
        // Written for the first cell of the rule, and moved along for the others.
        const first = parseRange(rule.range.split(/[ ,]+/)[0].replace(/\$/g, ""))!;
        const res = wb.evaluate(offsetFormula(rule.formula, row - first.r1, col - first.c1), sheet, row, col);
        const x = res instanceof Matrix ? res.get(0, 0) : res;
        hit = !isErr(x) && toBool(x) === true;
        break;
      }
      case "icons": {
        if (typeof v !== "number") break;
        const st = stats(wb, sheet, rule, range);
        const n = iconCount(rule.set);
        // Like Excel: equal bands between the smallest and the largest number.
        const pct = st.max > st.min ? ((v - st.min) / (st.max - st.min)) * 100 : 100;
        let index = 0;
        for (let i = 1; i < n; i++) if (pct >= Math.round((100 * i) / n)) index = i;
        out = { ...(out ?? {}), icon: { set: rule.set, index: rule.reverse ? n - 1 - index : index } };
        continue;
      }
      case "dataBar": {
        if (typeof v !== "number") break;
        const st = stats(wb, sheet, rule, range);
        const lo = Math.min(0, st.min);
        const span = st.max - lo || 1;
        out = { ...(out ?? {}), bar: { pct: Math.max(0, Math.min(1, (v - lo) / span)), color: rule.color } };
        continue;
      }
      case "colorScale": {
        if (typeof v !== "number") break;
        const st = stats(wb, sheet, rule, range);
        const span = st.max - st.min || 1;
        const t = (toNumber(v) as number - st.min) / span;
        const cs = rule.colors;
        const color = cs.length === 3 ? (t < 0.5 ? mix(cs[0], cs[1], t * 2) : mix(cs[1], cs[2], (t - 0.5) * 2)) : mix(cs[0], cs[1], t);
        out = { ...(out ?? {}), scale: color };
        continue;
      }
    }
    if (hit && "style" in rule) out = { ...out, style: { ...(out?.style ?? {}), ...rule.style } };
  }
  return out;
}

export const CF_PRESETS: { label: string; style: CellStyle }[] = [
  { label: "Light red fill with dark red text", style: { fill: "#ffc7ce", color: "#9c0006" } },
  { label: "Yellow fill with dark yellow text", style: { fill: "#ffeb9c", color: "#9c5700" } },
  { label: "Green fill with dark green text", style: { fill: "#c6efce", color: "#006100" } },
  { label: "Light red fill", style: { fill: "#ffc7ce" } },
  { label: "Red text", style: { color: "#c00000" } },
  { label: "Bold", style: { bold: true } },
];
