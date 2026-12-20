// AutoFill: continue a series (numbers, dates, "Item 1", months, weekdays) or copy a pattern.
import { offsetFormula } from "./parser";
import type { Cell } from "./workbook";
import { isDateFormat } from "./format";

const LISTS = [
  ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"],
  ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"],
  ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
  ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
  ["Q1", "Q2", "Q3", "Q4"],
];

function listOf(s: string): { list: string[]; index: number } | null {
  for (const list of LISTS) {
    const i = list.findIndex((x) => x.toLowerCase() === s.toLowerCase());
    if (i >= 0) return { list, index: i };
  }
  return null;
}

function matchCase(word: string, like: string) {
  if (like === like.toUpperCase()) return word.toUpperCase();
  if (like === like.toLowerCase()) return word.toLowerCase();
  return word;
}

/**
 * Produces `count` cells continuing `src` (cells in fill order). `step` is how far each
 * new cell is from the one it copies, in rows (dr) or columns (dc), for formula offsets.
 * Pass reverse=true when filling up or left.
 */
export function fillSeries(src: (Cell | undefined)[], count: number, dir: { dr: number; dc: number }, copyOnly = false): (Cell | undefined)[] {
  const n = src.length;
  const out: (Cell | undefined)[] = [];
  if (!n) return out;
  const vals = src.map((c) => (c?.f === undefined ? c?.v : undefined));
  const allNumbers = src.every((c) => c?.f === undefined && typeof c?.v === "number");
  const isDate = src.some((c) => isDateFormat(c?.s?.numFmt));

  // Linear numeric series
  let numeric: ((i: number) => number) | null = null;
  if (allNumbers && !copyOnly) {
    const ys = vals as number[];
    if (n === 1) numeric = isDate ? (i) => ys[0] + (i + 1) : null;
    else {
      // Least-squares line through the selection, like Excel.
      const xs = ys.map((_, i) => i);
      const mx = (n - 1) / 2;
      const my = ys.reduce((a, b) => a + b, 0) / n;
      let sxy = 0, sxx = 0;
      xs.forEach((x, i) => { sxy += (x - mx) * (ys[i] - my); sxx += (x - mx) ** 2; });
      const slope = sxy / sxx;
      const icpt = my - slope * mx;
      numeric = (i) => +(icpt + slope * (n + i)).toPrecision(15);
    }
  }

  // Text series: "Item 1", weekdays, months
  type TextGen = (i: number) => string;
  let textGen: TextGen | null = null;
  if (!numeric && !copyOnly && src.every((c) => c?.f === undefined && typeof c?.v === "string")) {
    const strs = vals as string[];
    const lists = strs.map(listOf);
    if (lists.every((l) => l && l.list === lists[0]!.list)) {
      const L = lists[0]!.list;
      const step = n > 1 ? (lists[1]!.index - lists[0]!.index + L.length) % L.length || 1 : 1;
      const last = lists[n - 1]!.index;
      textGen = (i) => matchCase(L[(last + step * (i + 1)) % L.length], strs[0]);
    } else {
      const parts = strs.map((s) => /^(.*?)(\d+)(\D*)$/.exec(s));
      if (parts.every((p) => p && p[1] === parts[0]![1] && p[3] === parts[0]![3])) {
        const nums = parts.map((p) => parseInt(p![2], 10));
        const step = n > 1 ? nums[n - 1] - nums[n - 2] : 1;
        const width = parts[0]![2].length;
        const pad = parts[0]![2].startsWith("0") ? width : 0;
        textGen = (i) => `${parts[0]![1]}${String(nums[n - 1] + step * (i + 1)).padStart(pad, "0")}${parts[0]![3]}`;
      }
    }
  }

  for (let i = 0; i < count; i++) {
    const base = src[i % n];
    if (numeric) {
      out.push({ ...base, v: numeric(i), f: undefined });
      continue;
    }
    if (textGen) {
      out.push({ ...base, v: textGen(i), f: undefined });
      continue;
    }
    if (base?.f !== undefined) {
      const dist = n * (Math.floor(i / n) + 1);
      out.push({ ...base, f: offsetFormula(base.f, dir.dr * dist, dir.dc * dist) });
    } else out.push(base ? { ...base } : undefined);
  }
  return out.map((c) => {
    if (!c) return c;
    const x = { ...c };
    if (x.f === undefined) delete x.f;
    if (x.v === undefined) delete x.v;
    delete x.note;
    return x;
  });
}
