// The workbook model: sheets, cells, styles, calculation, undo and structural edits.
import { key, unkey, MAX_COLS, MAX_ROWS, normRange, inRange, type Range } from "./address";
import { evaluateFormula, type EvalContext } from "./evaluator";
import { offsetFormula, tokenize, transformRefs, type RefInfo } from "./parser";
import { CellError, Matrix, compareValues, err, scalar, type Scalar, type Value } from "./values";
import type { PageSetup } from "../../shared/types";

export interface BorderSide {
  style: "thin" | "medium" | "thick" | "dashed" | "dotted" | "double";
  color?: string;
}

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  font?: string;
  size?: number;
  color?: string;
  fill?: string;
  align?: "left" | "center" | "right";
  valign?: "top" | "middle" | "bottom";
  wrap?: boolean;
  indent?: number;
  numFmt?: string;
  border?: { top?: BorderSide; right?: BorderSide; bottom?: BorderSide; left?: BorderSide };
}

/** Cells are replaced, never changed in place, so undo snapshots can share them. */
export interface Cell {
  /** Typed value; for formulas the last calculated value is not stored here. */
  v?: Scalar;
  /** Formula without the leading "=". */
  f?: string;
  s?: CellStyle;
  note?: string;
  link?: string;
}

export type ChartType = "column" | "bar" | "line" | "area" | "pie" | "doughnut" | "scatter";

export interface Chart {
  id: string;
  type: ChartType;
  /** Source data, e.g. "A1:C10" on the same sheet. */
  range: string;
  title: string;
  /** Position and size in pixels at 100% zoom, from the top-left of the grid. */
  x: number;
  y: number;
  w: number;
  h: number;
  legend: boolean;
  /** Series are in columns (true) or rows. */
  seriesInColumns: boolean;
  stacked?: boolean;
  colors?: string[];
}

export type CondRule =
  | { id: string; range: string; type: "cell"; op: "gt" | "lt" | "between" | "eq" | "ne" | "ge" | "le"; a: string; b?: string; style: CellStyle }
  | { id: string; range: string; type: "text"; op: "contains" | "begins" | "ends"; a: string; style: CellStyle }
  | { id: string; range: string; type: "top" | "bottom"; n: number; percent?: boolean; style: CellStyle }
  | { id: string; range: string; type: "aboveAvg" | "belowAvg" | "duplicate" | "unique" | "blank" | "error"; style: CellStyle }
  | { id: string; range: string; type: "dataBar"; color: string }
  | { id: string; range: string; type: "colorScale"; colors: string[] };

export interface FilterState {
  /** The filtered table, including its header row. */
  range: Range;
  /** Hidden values per column (absolute column index). */
  hidden: Record<number, string[]>;
  sort?: { col: number; desc: boolean };
}

export interface SheetPrint extends PageSetup {
  gridlines: boolean;
  headings: boolean;
  /** Shrink columns to fit the page width. */
  fitWidth: boolean;
  /** Optional print area, e.g. "A1:F40". */
  area?: string;
  header: string;
  footer: string;
}

export interface Sheet {
  id: string;
  name: string;
  cells: Map<number, Cell>;
  colWidths: Map<number, number>;
  rowHeights: Map<number, number>;
  hiddenRows: Set<number>;
  hiddenCols: Set<number>;
  merges: Range[];
  freeze: { rows: number; cols: number };
  showGrid: boolean;
  tabColor?: string;
  charts: Chart[];
  cond: CondRule[];
  filter?: FilterState;
  print: SheetPrint;
  /** Default column width in pixels. */
  defaultColWidth: number;
  defaultRowHeight: number;
}

export const DEFAULT_COL_WIDTH = 72;
export const DEFAULT_ROW_HEIGHT = 20;

let idCounter = 0;
export const uid = (p = "id") => `${p}${Date.now().toString(36)}${(idCounter++).toString(36)}`;

export function newSheet(name: string, page?: PageSetup): Sheet {
  return {
    id: uid("s"),
    name,
    cells: new Map(),
    colWidths: new Map(),
    rowHeights: new Map(),
    hiddenRows: new Set(),
    hiddenCols: new Set(),
    merges: [],
    freeze: { rows: 0, cols: 0 },
    showGrid: true,
    charts: [],
    cond: [],
    print: {
      size: page?.size ?? "A4",
      orientation: page?.orientation ?? "portrait",
      margins: page?.margins ?? { top: 19.1, right: 17.8, bottom: 19.1, left: 17.8 },
      gridlines: false,
      headings: false,
      fitWidth: true,
      header: "",
      footer: "Page {PAGE} of {PAGES}",
    },
    defaultColWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
  };
}

function cloneSheet(s: Sheet): Sheet {
  return {
    ...s,
    cells: new Map(s.cells),
    colWidths: new Map(s.colWidths),
    rowHeights: new Map(s.rowHeights),
    hiddenRows: new Set(s.hiddenRows),
    hiddenCols: new Set(s.hiddenCols),
    merges: s.merges.map((m) => ({ ...m })),
    freeze: { ...s.freeze },
    charts: s.charts.map((c) => ({ ...c })),
    cond: s.cond.map((c) => ({ ...c })),
    filter: s.filter ? { ...s.filter, range: { ...s.filter.range }, hidden: { ...s.filter.hidden } } : undefined,
    print: { ...s.print, margins: { ...s.print.margins } },
  };
}

interface Snapshot {
  sheets: Sheet[];
  names: Map<string, string>;
  active: number;
  label: string;
  /** Selection to restore. */
  sel?: unknown;
}

export interface WorkbookOptions {
  defaultFont: string;
  defaultFontSize: number;
}

export class Workbook {
  sheets: Sheet[] = [];
  active = 0;
  /** Defined names: NAME → reference or formula text (without "="). */
  names = new Map<string, string>();
  props: { title?: string; author?: string; created?: string } = {};
  opts: WorkbookOptions;

  private undoStack: Snapshot[] = [];
  private redoStack: Snapshot[] = [];
  private tx: Snapshot | null = null;
  private txDepth = 0;
  /** Called after any change (with the label of the change). */
  onChange: (label: string) => void = () => {};
  /** Supplies the selection to store with undo steps. */
  getSelection: () => unknown = () => undefined;
  onRestoreSelection: (sel: unknown) => void = () => {};

  private cache = new Map<string, Value | Matrix>();
  private computing = new Set<string>();
  private usedCache = new Map<string, { rows: number; cols: number }>();

  constructor(opts: WorkbookOptions = { defaultFont: "Aptos Narrow", defaultFontSize: 11 }) {
    this.opts = opts;
  }

  get sheet(): Sheet {
    return this.sheets[this.active];
  }

  sheetByName(name: string): Sheet | undefined {
    const n = name.toLowerCase();
    return this.sheets.find((s) => s.name.toLowerCase() === n);
  }

  sheetById(id: string): Sheet | undefined {
    return this.sheets.find((s) => s.id === id);
  }

  // ---------- transactions & undo ----------

  /** Runs a set of changes as one undo step. */
  transact<T>(label: string, fn: () => T): T {
    if (!this.tx) {
      this.tx = { sheets: this.sheets.map(cloneSheet), names: new Map(this.names), active: this.active, label, sel: this.getSelection() };
    }
    this.txDepth++;
    try {
      return fn();
    } finally {
      this.txDepth--;
      if (this.txDepth === 0) {
        this.undoStack.push(this.tx!);
        if (this.undoStack.length > 200) this.undoStack.shift();
        this.redoStack = [];
        this.tx = null;
        this.invalidate();
        this.onChange(label);
      }
    }
  }

  canUndo() {
    return this.undoStack.length > 0;
  }
  canRedo() {
    return this.redoStack.length > 0;
  }
  undoLabel() {
    return this.undoStack[this.undoStack.length - 1]?.label;
  }

  undo() {
    const snap = this.undoStack.pop();
    if (!snap) return;
    this.redoStack.push({ sheets: this.sheets, names: this.names, active: this.active, label: snap.label, sel: this.getSelection() });
    this.restore(snap);
  }

  redo() {
    const snap = this.redoStack.pop();
    if (!snap) return;
    this.undoStack.push({ sheets: this.sheets.map(cloneSheet), names: new Map(this.names), active: this.active, label: snap.label, sel: this.getSelection() });
    this.restore(snap);
  }

  private restore(snap: Snapshot) {
    this.sheets = snap.sheets.map(cloneSheet);
    this.names = new Map(snap.names);
    this.active = Math.min(snap.active, this.sheets.length - 1);
    this.invalidate();
    if (snap.sel) this.onRestoreSelection(snap.sel);
    this.onChange("undo");
  }

  clearHistory() {
    this.undoStack = [];
    this.redoStack = [];
  }

  private assertTx() {
    if (!this.tx) throw new Error("Workbook changes must run inside transact()");
  }

  invalidate() {
    this.cache.clear();
    this.usedCache.clear();
  }

  // ---------- cells ----------

  getCell(sheet: Sheet, row: number, col: number): Cell | undefined {
    return sheet.cells.get(key(row, col));
  }

  setCell(sheet: Sheet, row: number, col: number, cell: Cell | undefined) {
    this.assertTx();
    const k = key(row, col);
    if (!cell || (cell.v === undefined && cell.f === undefined && !cell.s && !cell.note && !cell.link)) sheet.cells.delete(k);
    else {
      const c: Cell = { ...cell };
      if (c.v === null || c.v === undefined) delete c.v;
      if (c.s && !Object.keys(c.s).length) delete c.s;
      sheet.cells.set(k, c);
    }
  }

  /** Changes part of a cell, keeping the rest. */
  patchCell(sheet: Sheet, row: number, col: number, patch: Partial<Cell>) {
    const cur = this.getCell(sheet, row, col) ?? {};
    this.setCell(sheet, row, col, { ...cur, ...patch });
  }

  /** Sets typed content: a value, or a formula when the text starts with "=". */
  setContent(sheet: Sheet, row: number, col: number, value: Scalar, formula?: string, numFmt?: string) {
    const cur = this.getCell(sheet, row, col);
    const next: Cell = { ...cur };
    delete next.v;
    delete next.f;
    if (formula !== undefined) next.f = formula;
    else if (value !== null) next.v = value;
    if (numFmt && !cur?.s?.numFmt) next.s = { ...(cur?.s ?? {}), numFmt };
    this.setCell(sheet, row, col, next);
  }

  styleRange(sheet: Sheet, r: Range, fn: (s: CellStyle, row: number, col: number) => CellStyle) {
    this.assertTx();
    const n = normRange(r);
    const used = this.used(sheet);
    // Whole rows/columns only touch the used area.
    const r2 = n.r2 === MAX_ROWS - 1 ? Math.max(n.r1, used.rows - 1) : n.r2;
    const c2 = n.c2 === MAX_COLS - 1 ? Math.max(n.c1, used.cols - 1) : n.c2;
    for (let row = n.r1; row <= r2; row++) {
      for (let col = n.c1; col <= c2; col++) {
        const cur = this.getCell(sheet, row, col);
        const s = fn({ ...(cur?.s ?? {}) }, row, col);
        for (const k of Object.keys(s) as (keyof CellStyle)[]) if (s[k] === undefined || s[k] === false) delete s[k];
        this.setCell(sheet, row, col, { ...cur, s });
      }
    }
  }

  /** Rows and columns in use (1 past the last non-empty cell). */
  used(sheet: Sheet): { rows: number; cols: number } {
    const hit = this.usedCache.get(sheet.id);
    if (hit) return hit;
    let rows = 0;
    let cols = 0;
    for (const k of sheet.cells.keys()) {
      const r = Math.floor(k / MAX_COLS);
      const c = k % MAX_COLS;
      if (r + 1 > rows) rows = r + 1;
      if (c + 1 > cols) cols = c + 1;
    }
    for (const m of sheet.merges) {
      rows = Math.max(rows, m.r2 + 1);
      cols = Math.max(cols, m.c2 + 1);
    }
    const res = { rows, cols };
    this.usedCache.set(sheet.id, res);
    return res;
  }

  /** The used area including only cells with content (for Ctrl+End, printing and export). */
  contentRange(sheet: Sheet): Range | null {
    let r1 = Infinity, c1 = Infinity, r2 = -1, c2 = -1;
    for (const [k, c] of sheet.cells) {
      if (c.v === undefined && c.f === undefined) continue;
      const { row, col } = unkey(k);
      r1 = Math.min(r1, row);
      c1 = Math.min(c1, col);
      r2 = Math.max(r2, row);
      c2 = Math.max(c2, col);
    }
    return r2 < 0 ? null : { r1, c1, r2, c2 };
  }

  // ---------- calculation ----------

  /** The value of a cell (formulas calculated). */
  value(sheet: Sheet, row: number, col: number): Value {
    const cell = sheet.cells.get(key(row, col));
    if (!cell) return null;
    if (cell.f === undefined) return cell.v ?? null;
    const ck = `${sheet.id}:${row}:${col}`;
    const hit = this.cache.get(ck);
    if (hit !== undefined) return scalar(hit);
    if (this.computing.has(ck)) return err("#CIRC!", "This formula refers to its own cell, directly or indirectly.");
    this.computing.add(ck);
    try {
      const res = evaluateFormula(cell.f, this.ctx(sheet, row, col));
      const v = scalar(res);
      // Numbers are stored to 15 significant digits, like Excel.
      const out = typeof v === "number" ? (isFinite(v) ? +v.toPrecision(15) : err("#NUM!")) : v;
      this.cache.set(ck, out);
      return out;
    } finally {
      this.computing.delete(ck);
    }
  }

  /** Evaluates a formula as if it were in the given cell, without storing it. */
  evaluate(formula: string, sheet: Sheet, row = 0, col = 0): Value | Matrix {
    return evaluateFormula(formula, this.ctx(sheet, row, col));
  }

  private ctx(sheet: Sheet, row: number, col: number): EvalContext {
    return {
      sheet: sheet.name,
      row,
      col,
      cell: (name, r, c) => {
        const s = name === sheet.name ? sheet : this.sheetByName(name);
        return s ? this.value(s, r, c) : err("#REF!");
      },
      range: (name, r1, c1, r2, c2) => {
        const s = name === sheet.name ? sheet : this.sheetByName(name);
        if (!s) return null;
        const u = this.used(s);
        const rr2 = Math.min(r2, Math.max(r1, u.rows - 1));
        const cc2 = Math.min(c2, Math.max(c1, u.cols - 1));
        // Whole columns/rows beyond the data become a one-cell-wide block of blanks.
        const rows: Value[][] = [];
        for (let r = r1; r <= rr2; r++) {
          const line: Value[] = [];
          for (let c = c1; c <= cc2; c++) line.push(this.value(s, r, c));
          rows.push(line);
        }
        return new Matrix(rows, { sheet: s.name, r: r1, c: c1 });
      },
      name: (n) => {
        const def = this.names.get(n.toUpperCase());
        if (def === undefined) return null;
        const ref = parseRefText(def);
        return ref ?? def;
      },
      sheetExists: (n) => n === sheet.name || !!this.sheetByName(n),
    };
  }

  // ---------- sheets ----------

  addSheet(name?: string, at = this.sheets.length, page?: PageSetup): Sheet {
    this.assertTx();
    const s = newSheet(name ?? this.nextSheetName(), page);
    this.sheets.splice(at, 0, s);
    return s;
  }

  nextSheetName(base = "Sheet") {
    let i = this.sheets.length + 1;
    while (this.sheetByName(`${base}${i}`)) i++;
    return `${base}${i}`;
  }

  renameSheet(sheet: Sheet, name: string) {
    this.assertTx();
    const old = sheet.name;
    sheet.name = name;
    // Update references to the sheet in every formula.
    this.rewriteAll((f) => transformRefs(f, (r) => {
      if (r.sheet !== undefined && r.sheet.toLowerCase() === old.toLowerCase()) r.sheet = name;
      return r;
    }));
  }

  deleteSheet(index: number) {
    this.assertTx();
    const [gone] = this.sheets.splice(index, 1);
    this.rewriteAll((f) => transformRefs(f, (r) => (r.sheet !== undefined && r.sheet.toLowerCase() === gone.name.toLowerCase() ? null : r)));
    this.active = Math.max(0, Math.min(this.active, this.sheets.length - 1));
  }

  duplicateSheet(index: number): Sheet {
    this.assertTx();
    const src = this.sheets[index];
    const copy = cloneSheet(src);
    copy.id = uid("s");
    copy.charts = copy.charts.map((c) => ({ ...c, id: uid("ch") }));
    let n = 2;
    while (this.sheetByName(`${src.name} (${n})`)) n++;
    copy.name = `${src.name} (${n})`;
    this.sheets.splice(index + 1, 0, copy);
    return copy;
  }

  moveSheet(from: number, to: number) {
    this.assertTx();
    const activeId = this.sheet.id;
    const [s] = this.sheets.splice(from, 1);
    this.sheets.splice(to, 0, s);
    this.active = this.sheets.findIndex((x) => x.id === activeId);
  }

  private rewriteAll(fn: (f: string) => string, only?: (sheet: Sheet) => boolean) {
    for (const s of this.sheets) {
      if (only && !only(s)) continue;
      for (const [k, c] of s.cells) {
        if (c.f === undefined) continue;
        const f = fn(c.f);
        if (f !== c.f) s.cells.set(k, { ...c, f });
      }
    }
    for (const [n, d] of this.names) this.names.set(n, fn(d));
  }

  // ---------- insert / delete rows and columns ----------

  insertRows(sheet: Sheet, at: number, count: number) {
    this.shiftAxis(sheet, "row", at, count);
  }
  deleteRows(sheet: Sheet, at: number, count: number) {
    this.shiftAxis(sheet, "row", at, -count);
  }
  insertCols(sheet: Sheet, at: number, count: number) {
    this.shiftAxis(sheet, "col", at, count);
  }
  deleteCols(sheet: Sheet, at: number, count: number) {
    this.shiftAxis(sheet, "col", at, -count);
  }

  /** Inserts (delta > 0) or deletes (delta < 0) rows or columns at index `at`. */
  private shiftAxis(sheet: Sheet, axis: "row" | "col", at: number, delta: number) {
    this.assertTx();
    const isRow = axis === "row";
    const del = delta < 0 ? -delta : 0;
    const map = (i: number): number | null => {
      if (i < at) return i;
      if (delta > 0) return i + delta;
      if (i < at + del) return null;
      return i - del;
    };
    // Cells
    const cells = new Map<number, Cell>();
    for (const [k, c] of sheet.cells) {
      const { row, col } = unkey(k);
      const n = map(isRow ? row : col);
      if (n === null || n >= (isRow ? MAX_ROWS : MAX_COLS)) continue;
      cells.set(isRow ? key(n, col) : key(row, n), c);
    }
    sheet.cells = cells;
    // Sizes and hidden flags
    const remapMap = (m: Map<number, number>) => {
      const out = new Map<number, number>();
      for (const [i, v] of m) {
        const n = map(i);
        if (n !== null) out.set(n, v);
      }
      return out;
    };
    const remapSet = (s: Set<number>) => new Set([...s].map(map).filter((x): x is number => x !== null));
    if (isRow) {
      sheet.rowHeights = remapMap(sheet.rowHeights);
      sheet.hiddenRows = remapSet(sheet.hiddenRows);
    } else {
      sheet.colWidths = remapMap(sheet.colWidths);
      sheet.hiddenCols = remapSet(sheet.hiddenCols);
    }
    // Merges
    sheet.merges = sheet.merges
      .map((m) => adjustRange(m, isRow, at, delta))
      .filter((m): m is Range => !!m && (m.r1 !== m.r2 || m.c1 !== m.c2));
    if (sheet.filter) {
      const r = adjustRange(sheet.filter.range, isRow, at, delta);
      if (r) sheet.filter.range = r;
      else sheet.filter = undefined;
    }
    // Formulas everywhere that refer to this sheet
    const adjust = (formulaSheet: Sheet) => (r: RefInfo): RefInfo | null => {
      const target = r.sheet ?? formulaSheet.name;
      if (target.toLowerCase() !== sheet.name.toLowerCase()) return r;
      if ((isRow && r.kind === "cols") || (!isRow && r.kind === "rows")) return r;
      const out = adjustRange({ r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2 }, isRow, at, delta);
      if (!out) return null;
      return { ...r, ...out };
    };
    for (const s of this.sheets) {
      const fn = adjust(s);
      for (const [k, c] of s.cells) {
        if (c.f === undefined) continue;
        const f = transformRefs(c.f, fn);
        if (f !== c.f) s.cells.set(k, { ...c, f });
      }
    }
    for (const [n, d] of this.names) this.names.set(n, transformRefs(d, adjust(sheet)));
    // Conditional formats and charts keep their ranges in A1 text.
    const fixText = (text: string) => transformRefs(text, adjust(sheet));
    sheet.cond = sheet.cond.map((c) => ({ ...c, range: fixText(c.range) })).filter((c) => !c.range.includes("#REF!"));
    sheet.charts = sheet.charts.map((c) => ({ ...c, range: fixText(c.range) }));
  }

  // ---------- sorting ----------

  /** Sorts the rows of a range by one or more columns. */
  sortRange(sheet: Sheet, r: Range, keys: { col: number; desc: boolean }[], hasHeader: boolean) {
    this.assertTx();
    const n = normRange(r);
    const start = hasHeader ? n.r1 + 1 : n.r1;
    const rows: { idx: number; cells: (Cell | undefined)[]; vals: Value[] }[] = [];
    for (let row = start; row <= n.r2; row++) {
      const cells: (Cell | undefined)[] = [];
      const vals: Value[] = [];
      for (let col = n.c1; col <= n.c2; col++) {
        cells.push(this.getCell(sheet, row, col));
        vals.push(this.value(sheet, row, col));
      }
      rows.push({ idx: row, cells, vals });
    }
    rows.sort((a, b) => {
      for (const k of keys) {
        const i = k.col - n.c1;
        const x = a.vals[i];
        const y = b.vals[i];
        // Blanks always sort last.
        if (x === null && y !== null) return 1;
        if (y === null && x !== null) return -1;
        let c = x instanceof CellError || y instanceof CellError ? 0 : compareValues(x, y);
        if (k.desc) c = -c;
        if (c) return c;
      }
      return a.idx - b.idx;
    });
    rows.forEach((rowData, i) => {
      const target = start + i;
      rowData.cells.forEach((cell, j) => {
        const col = n.c1 + j;
        const moved = cell?.f !== undefined ? { ...cell, f: offsetFormula(cell.f, target - rowData.idx, 0) } : cell;
        this.setCell(sheet, target, col, moved);
      });
    });
  }

  // ---------- merges ----------

  mergeAt(sheet: Sheet, row: number, col: number): Range | undefined {
    return sheet.merges.find((m) => inRange(m, row, col));
  }
}

function adjustRange(r: Range, isRow: boolean, at: number, delta: number): Range | null {
  let a = isRow ? r.r1 : r.c1;
  let b = isRow ? r.r2 : r.c2;
  if (delta > 0) {
    if (a >= at) a += delta;
    if (b >= at) b += delta;
  } else {
    const del = -delta;
    const end = at + del - 1;
    if (a >= at && b <= end) return null; // entirely deleted
    if (a > end) a -= del;
    else if (a >= at) a = at;
    if (b > end) b -= del;
    else if (b >= at) b = at - 1;
    if (b < a) return null;
  }
  return isRow ? { ...r, r1: a, r2: b } : { ...r, c1: a, c2: b };
}

/** Parses a reference such as "Sheet1!$A$1:$B$4" (used by defined names). */
export function parseRefText(text: string): RefInfo | null {
  try {
    const toks = tokenize(text.trim().replace(/^=/, "")).filter((t) => t.type !== "ws");
    return toks.length === 1 && toks[0].type === "ref" ? toks[0].ref! : null;
  } catch {
    return null;
  }
}
