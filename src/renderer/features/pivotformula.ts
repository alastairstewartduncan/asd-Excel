// Pivot tables as formulas: GROUPBY and PIVOTBY, so they stay up to date and work in Excel too.
import { addr, colName, quoteSheet, type Range } from "../engine/address";
import { parseFormula, type Node } from "../engine/parser";
import type { Sheet, Workbook } from "../engine/workbook";

export const PIVOT_FNS = [
  ["SUM", "Sum"], ["COUNTA", "Count"], ["AVERAGE", "Average"], ["MAX", "Largest"], ["MIN", "Smallest"], ["MEDIAN", "Median"], ["PERCENTOF", "% of total"],
] as const;

export interface PivotDef {
  /** The table, headings included, as it goes in the formula. */
  source: string;
  /** Column numbers in the table, from 1. */
  rows: number[];
  across?: number;
  values: { field: number; fn: string }[];
  totals: boolean;
  sort: "label" | "largest" | "smallest";
  filter?: { field: number; value: string | number | boolean };
}

/** The table's range. Whole columns when nothing else is in them, so rows added later are counted. */
export function sourceText(wb: Workbook, sh: Sheet, r: Range): string {
  const used = wb.used(sh);
  let alone = r.r1 === 0;
  for (let row = r.r2 + 1; alone && row < used.rows; row++) for (let c = r.c1; c <= r.c2; c++) if (wb.hasContent(sh, row, c)) alone = false;
  const sheet = `${quoteSheet(sh.name)}!`;
  return alone ? `TRIMRANGE(${sheet}$${colName(r.c1)}:$${colName(r.c2)})` : `${sheet}${addr(r.r1, r.c1, true, true)}:${addr(r.r2, r.c2, true, true)}`;
}

/** Why a layout can't be made, or null when it can. */
export function pivotProblem(p: PivotDef): string | null {
  if (!p.rows.length) return "Pick at least one field for the rows.";
  if (!p.values.length) return "Pick at least one value to work out.";
  const { sameField, sameFn } = alike(p);
  if (p.across && !sameField && !sameFn) return "With a field across the top, use the same field or the same calculation for every value.";
  return null;
}

const alike = (p: PivotDef) => ({ sameField: p.values.every((v) => v.field === p.values[0].field), sameFn: p.values.every((v) => v.fn === p.values[0].fn) });

export function pivotFormula(p: PivotDef): string {
  const cols = (...n: number[]) => `CHOOSECOLS(d,${n.join(",")})`;
  const { sameField, sameFn } = alike(p);
  const depth = !p.totals ? 0 : 1;
  const order = p.sort === "label" ? "" : p.sort === "largest" ? `-${p.rows.length + 1}` : `${p.rows.length + 1}`;
  const v = p.filter?.value;
  const filter = p.filter ? `${cols(p.filter.field)}=${typeof v === "string" ? `"${v.replace(/"/g, '""')}"` : typeof v === "boolean" ? String(v).toUpperCase() : v}` : "";
  const trim = (s: string) => s.replace(/,+\)$/, ")");
  const table = (fields: number[], fn: string, sort: string) => trim(p.across
    ? `PIVOTBY(${cols(...p.rows)},${cols(p.across)},${cols(...fields)},${fn},3,${depth},${sort},${depth},,${filter})`
    : `GROUPBY(${cols(...p.rows)},${cols(...fields)},${fn},3,${depth},${sort},${filter})`);
  let body: string;
  if (sameFn) body = table(p.values.map((x) => x.field), p.values[0].fn, order);
  else if (sameField) body = table([p.values[0].field], `HSTACK(${p.values.map((x) => x.fn).join(",")})`, order);
  // Different fields with different calculations: side by side, in label order so the rows line up.
  else body = `HSTACK(${p.values.map((x, i) => (i ? `DROP(${table([x.field], x.fn, "")},,${p.rows.length})` : table([x.field], x.fn, ""))).join(",")})`;
  return `LET(d,${p.source},${body})`;
}

/** Reads a pivot table back from its formula, or null when the formula is something else. */
export function readPivot(formula: string): PivotDef | null {
  const m = /^LET\(d,(.+?),((?:GROUPBY|PIVOTBY|HSTACK)\(.*)\)$/s.exec(formula);
  if (!m) return null;
  const nums = (n: Node | undefined): number[] | null => (n?.t === "fn" && n.name === "CHOOSECOLS" ? n.args.slice(1).map((a) => (a.t === "num" ? a.v : NaN)) : null);
  const fns = (n: Node | undefined): string[] => (n?.t === "name" ? [n.name.toUpperCase()] : n?.t === "fn" && n.name === "HSTACK" ? n.args.flatMap(fns) : []);
  const number = (n: Node | undefined) => (n?.t === "num" ? n.v : n?.t === "un" && n.a.t === "num" ? -n.a.v : 0);
  const one = (n: Node): PivotDef | null => {
    if (n.t !== "fn" || (n.name !== "GROUPBY" && n.name !== "PIVOTBY")) return null;
    const pivot = n.name === "PIVOTBY";
    const a = n.args;
    const rows = nums(a[0]), across = pivot ? nums(a[1]) : null, vals = nums(a[pivot ? 2 : 1]), f = fns(a[pivot ? 3 : 2]);
    if (!rows || !vals || !f.length || (pivot && !across)) return null;
    const cond = a[pivot ? 9 : 6];
    const field = cond?.t === "bin" ? nums(cond.a) : null;
    const lit = cond?.t === "bin" && (cond.b.t === "str" || cond.b.t === "num" || cond.b.t === "bool") ? cond.b.v : undefined;
    const sort = number(a[pivot ? 6 : 5]);
    return {
      source: m[1], rows, across: across?.[0], totals: number(a[pivot ? 5 : 4]) !== 0, sort: sort < 0 ? "largest" : sort > 0 ? "smallest" : "label",
      values: vals.length > 1 ? vals.map((x) => ({ field: x, fn: f[0] })) : f.map((fn) => ({ field: vals[0], fn })),
      filter: field && lit !== undefined ? { field: field[0], value: lit } : undefined,
    };
  };
  try {
    const body = parseFormula(m[2]);
    if (body.t === "fn" && body.name === "HSTACK") {
      const parts = body.args.map((x) => one(x.t === "fn" && x.name === "DROP" ? x.args[0] : x));
      const first = parts[0];
      return first && parts.every((x) => !!x) ? { ...first, values: parts.flatMap((x) => x!.values) } : null;
    }
    return one(body);
  } catch {
    return null;
  }
}
