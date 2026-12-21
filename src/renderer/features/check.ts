// Workbook Check: looks for the usual spreadsheet mistakes and knows how to put most of them right.
import { addr, key, parseAddr, unkey } from "../engine/address";
import { isTextFormat, parseInput } from "../engine/format";
import { formulaRefs, offsetFormula, parseFormula } from "../engine/parser";
import { isErr } from "../engine/values";
import type { Cell, Sheet, Workbook } from "../engine/workbook";

export interface Finding {
  kind: "error" | "odd" | "typed" | "short" | "text" | "spaces";
  sheetId: string;
  row: number;
  col: number;
  what: string;
  /** The formula or value that puts it right. */
  fix?: { f?: string; v?: string | number | boolean; numFmt?: string };
}

export const KINDS: Record<Finding["kind"], { title: string; why: string; fix: string }> = {
  error: { title: "Errors", why: "These formulas show an error. Cells that only pass on another cell's error aren't listed.", fix: "" },
  odd: { title: "Formulas that don't match their neighbours", why: "The formulas above and below follow one pattern and this one doesn't.", fix: "Match the neighbours" },
  typed: { title: "Numbers typed over a formula", why: "Everything above and below is worked out, but these are typed in.", fix: "Put the formula back" },
  short: { title: "Totals that miss a row", why: "There are more numbers between the end of the range and the total.", fix: "Include the missing rows" },
  text: { title: "Numbers stored as text", why: "Totals leave these out, because they are text.", fix: "Turn into numbers" },
  spaces: { title: "Stray spaces", why: "Spaces at the start or end stop lookups and filters from matching.", fix: "Remove the spaces" },
};

/** Looks through every sheet that isn't hidden. */
export function checkWorkbook(wb: Workbook, currency = "£", limit = 500): Finding[] {
  const out: Finding[] = [];
  const count = new Map<string, number>();
  const add = (f: Finding) => {
    const n = (count.get(f.kind) ?? 0) + 1;
    count.set(f.kind, n);
    if (n <= limit) out.push(f);
  };
  for (const sh of wb.sheets) {
    if (sh.hidden) continue;
    const cells = [...sh.cells].map(([k, cell]) => ({ ...unkey(k), cell })).sort((a, b) => a.row - b.row || a.col - b.col);
    for (const { row, col, cell } of cells) {
      const at = { sheetId: sh.id, row, col };
      if (cell.f !== undefined) {
        const v = wb.value(sh, row, col);
        if (isErr(v)) {
          if (!passedOn(wb, sh, cell.f)) add({ ...at, kind: "error", what: `${v.code}${v.message ? `: ${v.message}` : ""}` });
          continue;
        }
        const want = pattern(sh, row, col);
        if (want !== null && want !== norm(cell.f)) {
          add({ ...at, kind: "odd", what: `=${cell.f}`, fix: { f: want } });
          continue;
        }
        const longer = missedRows(wb, sh, row, col, cell.f);
        if (longer) add({ ...at, kind: "short", what: `=${cell.f}`, fix: { f: longer } });
        continue;
      }
      if (typeof cell.v === "number") {
        const want = pattern(sh, row, col);
        if (want !== null) add({ ...at, kind: "typed", what: String(cell.v), fix: { f: want } });
        continue;
      }
      if (typeof cell.v !== "string" || !cell.v) continue;
      const t = cell.v.replace(/^[\s\u00a0]+|[\s\u00a0]+$/g, "");
      if (t && looksNumeric(t) && !isTextFormat(cell.s?.numFmt)) {
        const p = parseInput(t, currency);
        if (typeof p.value === "number") {
          add({ ...at, kind: "text", what: cell.v, fix: { v: p.value, numFmt: p.format } });
          continue;
        }
      }
      if (t !== cell.v && !cell.v.includes("\n")) add({ ...at, kind: "spaces", what: `"${cell.v}"`, fix: { v: t } });
    }
  }
  return out;
}

const norm = (f: string) => offsetFormula(f, 0, 0);

/** Plain amounts only. Codes and phone numbers (leading zeros, very long) are meant to be text. */
const looksNumeric = (t: string) => /^[-+(]?[£$€]?\d[\d,]*(\.\d+)?%?\)?$/.test(t) && !/^[-+]?0\d/.test(t) && !t.startsWith("+") && t.replace(/\D/g, "").length <= 12;

/** The formula the cells around a cell agree on, or null. Needs three neighbours, some above and some below. */
function pattern(sh: Sheet, row: number, col: number): string | null {
  const near = (dr: number, dc: number) => {
    const f = sh.cells.get(key(row + dr, col + dc))?.f;
    if (row + dr < 0 || col + dc < 0 || f === undefined) return null;
    const moved = offsetFormula(f, -dr, -dc);
    return moved.includes("#REF!") ? null : moved;
  };
  for (const [dr, dc] of [[1, 0], [0, 1]]) {
    const a = near(-dr, -dc), b = near(dr, dc);
    if (a === null || a !== b) continue;
    if (near(-2 * dr, -2 * dc) === a || near(2 * dr, 2 * dc) === a) return a;
  }
  return null;
}

/** True when a formula's error comes from a cell it uses. */
function passedOn(wb: Workbook, sh: Sheet, f: string): boolean {
  try {
    return formulaRefs(f).some(({ ref }) => {
      const s = ref.sheet === undefined ? sh : wb.sheetByName(ref.sheet);
      if (!s) return false;
      const r1 = Math.max(0, ref.r1), c1 = Math.max(0, ref.c1);
      const used = wb.used(s);
      const r2 = Math.min(ref.r2, used.rows - 1), c2 = Math.min(ref.c2, used.cols - 1);
      if ((r2 - r1 + 1) * (c2 - c1 + 1) > 20000) return false;
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (isErr(wb.value(s, r, c))) return true;
      return false;
    });
  } catch {
    return false;
  }
}

/** For a total such as =SUM(B2:B8) sitting in B11: the formula with B9:B10 included, when they hold numbers. */
function missedRows(wb: Workbook, sh: Sheet, row: number, col: number, f: string): string | null {
  const m = /^(SUM|AVERAGE|COUNT|COUNTA|MIN|MAX)\((\$?[A-Z]{1,3}\$?\d+):(\$?)([A-Z]{1,3})(\$?)(\d+)\)$/i.exec(f);
  if (!m) return null;
  const from = parseAddr(m[2].replace(/\$/g, "")), to = parseAddr(m[4] + m[6]);
  if (!from || !to || from.col !== col || to.col !== col || to.row >= row - 1 || from.row > to.row) return null;
  let last = to.row;
  for (let r = to.row + 1; r < row; r++) {
    const c = sh.cells.get(key(r, col));
    // Another total in between means the ranges are meant to be separate.
    if (c?.f && /^(SUM|SUBTOTAL|AVERAGE|COUNT)/i.test(c.f)) return null;
    if (typeof wb.value(sh, r, col) !== "number") break;
    last = r;
  }
  return last > to.row ? `${m[1]}(${m[2]}:${m[3]}${m[4]}${m[5]}${last + 1})` : null;
}

/** Puts findings right. Call inside a transaction. */
export function fixFindings(wb: Workbook, list: Finding[]): number {
  let n = 0;
  for (const x of list) {
    const sh = wb.sheetById(x.sheetId);
    if (!x.fix || !sh) continue;
    const cell: Cell | undefined = wb.getCell(sh, x.row, x.col);
    if (x.fix.f !== undefined) {
      parseFormula(x.fix.f);
      wb.setContent(sh, x.row, x.col, null, x.fix.f);
    } else {
      wb.setContent(sh, x.row, x.col, x.fix.v ?? null, undefined, cell?.s?.numFmt ? undefined : x.fix.numFmt);
      if (x.kind === "text" && cell?.s?.align === "left") wb.patchCell(sh, x.row, x.col, { s: { ...cell.s, align: undefined } });
    }
    n++;
  }
  return n;
}

export const where = (wb: Workbook, x: Finding) => `${wb.sheets.length > 1 ? `${wb.sheetById(x.sheetId)?.name} ` : ""}${addr(x.row, x.col)}`;
