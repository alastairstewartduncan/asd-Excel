// The PivotTable pane: pick fields and watch the table change. The result is one formula, so it's always live.
import { addr, normRange, type Range } from "../engine/address";
import { formatValue } from "../engine/format";
import { isErr, Matrix } from "../engine/values";
import { uid, type Sheet } from "../engine/workbook";
import { PIVOT_FNS, pivotFormula, pivotProblem, readPivot, sourceText, type PivotDef } from "../features/pivotformula";
import { scrollToTop } from "../grid/grid";
import { currentRegion } from "../grid/select";
import * as ops from "../ops";
import { S, curRange } from "../state";
import { h, icon, toast } from "../ui/dom";
import { makePane, showPane } from "./pane";

let body: HTMLElement;
let def: PivotDef | null = null;
/** Where the table being edited is. */
let target: { sheetId: string; row: number; col: number } | null = null;

export function buildPivotPane(): HTMLElement {
  body = h("div", { class: "pivot-body" });
  return makePane("pivot", "PivotTable", "Table2", [body], render);
}

/** The pivot table whose results cover the active cell. */
function pivotAtCursor(): { def: PivotDef; row: number; col: number } | null {
  const sh = S.wb.sheet;
  const { row, col } = S.sel.active;
  const at = S.wb.spillAt(sh, row, col) ?? { row, col };
  const f = S.wb.getCell(sh, at.row, at.col)?.f;
  const d = f ? readPivot(f) : null;
  return d && { def: d, row: at.row, col: at.col };
}

export const onPivot = () => !!pivotAtCursor();

/** Insert ▸ PivotTable: starts from the table at the cursor, or edits the pivot table there. */
export function openPivot() {
  const here = pivotAtCursor();
  if (here) {
    def = here.def;
    target = { sheetId: S.wb.sheet.id, row: here.row, col: here.col };
    return showPane("pivot");
  }
  const sel = normRange(curRange());
  const r = sel.r1 !== sel.r2 && sel.c1 !== sel.c2 ? ops.selectedRanges()[0] : currentRegion(sel.r1, sel.c1);
  if (!r || r.r2 - r.r1 < 1 || r.c2 - r.c1 < 1) return toast("Select a cell in a table with headings first.");
  const src = S.wb.sheet;
  def = suggest(src, r);
  const problem = pivotProblem(def);
  if (problem) return toast(problem);
  const fmt = S.wb.numFmt(src, r.r1 + 1, r.c1 + def.values[0].field - 1);
  const start = def;
  ops.tx("Insert PivotTable", () => {
    let name = "Pivot", n = 2;
    while (S.wb.sheetByName(name)) name = `Pivot ${n++}`;
    const sh = S.wb.addSheet(name, S.wb.sheets.indexOf(src) + 1);
    sh.rowHeights.set(0, 26);
    sh.colWidths.set(0, 150);
    for (let c = 1; c < 12; c++) sh.colWidths.set(c, 100);
    S.wb.setContent(sh, 2, 0, null, pivotFormula(start));
    S.wb.patchCell(sh, 2, 0, { s: { ...(fmt ? { numFmt: fmt } : {}), bold: true } });
    S.wb.setContent(sh, 0, 0, `Summary of ${src.name}`);
    S.wb.patchCell(sh, 0, 0, { s: { bold: true, size: 14 } });
    dress(sh, 2, 0, start);
    S.wb.active = S.wb.sheets.indexOf(sh);
    target = { sheetId: sh.id, row: 2, col: 0 };
  });
  S.sel = { active: { row: 2, col: 0 }, ranges: [{ r1: 2, c1: 0, r2: 2, c2: 0 }] };
  scrollToTop();
  showPane("pivot");
}

/** Heading and total rows stand out, wherever they end up, through conditional formatting. */
function dress(sh: Sheet, row: number, col: number, p: PivotDef) {
  const first = addr(row, col);
  const range = `${first}:${addr(row + 999, col + 25)}`;
  sh.cond = sh.cond.filter((c) => !c.range.startsWith(`${first}:`));
  const heads = p.across ? (p.values.length > 1 ? 2 : 1) : 1;
  const cell = addr(row, col);
  sh.cond.push(
    { id: uid("cf"), range, type: "formula", formula: `AND(OR($${cell}="Total",$${cell}="Grand Total"),${cell}<>"")`, style: { bold: true, fill: "#e2efda" } },
    { id: uid("cf"), range: `${first}:${addr(row + heads - 1, col + 25)}`, type: "formula", formula: `${cell}<>""`, style: { bold: true, fill: "#107c41", color: "#ffffff" } },
  );
}

/** A first guess: group by the first text column whose values repeat, and add up the last number column. */
function suggest(sh: Sheet, r: Range): PivotDef {
  const cols = Array.from({ length: r.c2 - r.c1 + 1 }, (_, i) => {
    const seen = new Set<unknown>();
    let nums = 0, n = 0;
    for (let row = r.r1 + 1; row <= Math.min(r.r2, r.r1 + 2000); row++) {
      const v = S.wb.value(sh, row, r.c1 + i);
      if (v === null) continue;
      n++;
      seen.add(v);
      if (typeof v === "number") nums++;
    }
    return { field: i + 1, number: n > 0 && nums / n > 0.8, kinds: seen.size, n };
  });
  const groups = cols.filter((c) => !c.number && c.kinds > 0).sort((a, b) => a.kinds - b.kinds);
  const pick = cols.find((c) => !c.number && c.kinds > 1 && c.kinds < c.n) ?? groups.find((c) => c.kinds > 1) ?? groups[0] ?? cols[0];
  const val = [...cols].reverse().find((c) => c.number && c !== pick);
  return { source: sourceText(S.wb, sh, r), rows: [pick.field], values: [val ? { field: val.field, fn: "SUM" } : { field: pick.field, fn: "COUNTA" }], totals: true, sort: "label" };
}

function apply(next: PivotDef) {
  const problem = pivotProblem(next);
  const sh = target && S.wb.sheetById(target.sheetId);
  if (!sh || !target) return;
  def = next;
  if (problem) return render(problem);
  const { row, col } = target;
  ops.tx("Change PivotTable", () => {
    S.wb.setContent(sh, row, col, null, pivotFormula(next));
    dress(sh, row, col, next);
  });
  render();
}

function render(problem?: string | void) {
  body.replaceChildren();
  const p = def;
  const sh = target && S.wb.sheetById(target.sheetId);
  if (!p || !sh || !target) {
    body.append(h("p", { class: "muted" }, "Select a cell in a table and choose Insert ▸ PivotTable."));
    return;
  }
  const src = S.wb.evaluate(p.source, sh, target.row, target.col);
  if (!(src instanceof Matrix)) {
    body.append(h("p", {}, "The table this came from can't be found any more."));
    return;
  }
  const fields = src.rows[0].map((v, i) => formatValue(v).text || `Column ${i + 1}`);
  const select = (items: [string, string][], value: string, onPick: (v: string) => void, label: string) => {
    const el = h("select", { class: "input", "aria-label": label, onchange: () => onPick(el.value) }, ...items.map(([v, l]) => h("option", { value: v }, l))) as HTMLSelectElement;
    el.value = value;
    return el;
  };
  const names: [string, string][] = fields.map((f, i) => [String(i + 1), f]);
  const remove = (title: string, run: () => void) => h("button", { class: "icon-btn", title, onclick: run }, icon("X", 14));
  const section = (title: string, ...kids: (HTMLElement | null)[]) => h("div", { class: "pivot-section" }, h("div", { class: "pane-sub" }, title), ...kids);
  const free = names.filter(([v]) => !p.rows.includes(+v) && p.across !== +v);

  body.append(
    section("Rows",
      ...p.rows.map((f, i) => h("div", { class: "pivot-row" }, select(names, String(f), (v) => apply({ ...p, rows: p.rows.map((x, j) => (j === i ? +v : x)) }), "Row field"),
        p.rows.length > 1 ? remove("Remove", () => apply({ ...p, rows: p.rows.filter((_, j) => j !== i) })) : null)),
      free.length && p.rows.length < 4 ? select([["", "Add a field…"], ...free], "", (v) => v && apply({ ...p, rows: [...p.rows, +v] }), "Add a row field") : null),
    section("Across the top", select([["", "Nothing"], ...names.filter(([v]) => !p.rows.includes(+v))], p.across ? String(p.across) : "", (v) => apply({ ...p, across: v ? +v : undefined }), "Column field")),
    section("Values",
      ...p.values.map((x, i) => h("div", { class: "pivot-row" },
        select(PIVOT_FNS.map(([v, l]) => [v, l]), x.fn, (fn) => apply({ ...p, values: p.values.map((y, j) => (j === i ? { ...y, fn } : y)) }), "Calculation"),
        select(names, String(x.field), (v) => apply({ ...p, values: p.values.map((y, j) => (j === i ? { ...y, field: +v } : y)) }), "Value field"),
        p.values.length > 1 ? remove("Remove", () => apply({ ...p, values: p.values.filter((_, j) => j !== i) })) : null)),
      p.values.length < 5 ? select([["", "Add a value…"], ...names], "", (v) => v && apply({ ...p, values: [...p.values, { field: +v, fn: numeric(src, +v) ? "SUM" : "COUNTA" }] }), "Add a value") : null),
    section("Only include",
      select([["", "Everything"], ...names], p.filter ? String(p.filter.field) : "", (v) => {
        const first = v ? choices(src, +v)[0] : undefined;
        apply({ ...p, filter: first === undefined ? undefined : { field: +v, value: first } });
      }, "Filter field"),
      p.filter ? select(choices(src, p.filter.field).map((c, i) => [String(i), formatValue(c).text]), String(choices(src, p.filter.field).indexOf(p.filter.value)), (i) => apply({ ...p, filter: { field: p.filter!.field, value: choices(src, p.filter!.field)[+i] } }), "Filter value") : null),
    section("Order", select([["label", "A to Z"], ["largest", "Largest first"], ["smallest", "Smallest first"]], p.sort, (v) => apply({ ...p, sort: v as PivotDef["sort"] }), "Order")),
    h("label", { class: "check" }, h("input", { type: "checkbox", checked: p.totals, onchange: (e: Event) => apply({ ...p, totals: (e.target as HTMLInputElement).checked }) }), " Show totals"),
    h("p", { class: "muted small" }, "This table is a formula, so it updates by itself when the data changes. It works in Microsoft 365 too."));
  const v = S.wb.value(sh, target.row, target.col);
  if (problem || isErr(v)) body.prepend(h("p", { class: "ai-error" }, problem || (isErr(v) ? v.message ?? v.code : "")));
}

const numeric = (m: Matrix, field: number) => m.rows.slice(1, 200).some((r) => typeof r[field - 1] === "number");

/** The different values in one field, for the filter. */
function choices(m: Matrix, field: number): (string | number | boolean)[] {
  const out = new Set<string | number | boolean>();
  for (const r of m.rows.slice(1)) {
    const v = r[field - 1];
    if (v !== null && !isErr(v)) out.add(v);
  }
  return [...out].sort((a, b) => (typeof a === "number" && typeof b === "number" ? a - b : String(a).localeCompare(String(b), "en-GB"))).slice(0, 500);
}
