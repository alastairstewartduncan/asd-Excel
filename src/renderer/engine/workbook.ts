// The workbook model: sheets, cells, styles, calculation, undo and structural edits.
import { addr, key, unkey, MAX_COLS, MAX_ROWS, normRange, inRange, rangesOverlap, type Range } from "./address";
import { Defer, canSpill, evaluateFormula, intersect, isStackOverflow, type EvalContext } from "./evaluator";
import "./library";
import { offsetFormula, parseFormula, tokenize, transformRefs, type RefInfo } from "./parser";
import { CellError, Matrix, compareValues, err, isErr, nowSerial, scalar, type Scalar, type Value } from "./values";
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
  /** The formula gives one value and never spills (from a workbook made before spilling formulas). */
  one?: boolean;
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
  /** Exact source of each series, for charts whose data isn't one block (from Excel files). */
  series?: ChartSeries[];
}

/** References are in A1 text and always include the sheet name. */
export interface ChartSeries {
  name?: string;
  nameRef?: string;
  cats?: string;
  vals: string;
}

export type CondRule =
  | { id: string; range: string; type: "cell"; op: "gt" | "lt" | "between" | "eq" | "ne" | "ge" | "le"; a: string; b?: string; style: CellStyle }
  | { id: string; range: string; type: "text"; op: "contains" | "begins" | "ends"; a: string; style: CellStyle }
  | { id: string; range: string; type: "top" | "bottom"; n: number; percent?: boolean; style: CellStyle }
  | { id: string; range: string; type: "aboveAvg" | "belowAvg" | "duplicate" | "unique" | "blank" | "error"; style: CellStyle }
  | { id: string; range: string; type: "dataBar"; color: string }
  | { id: string; range: string; type: "colorScale"; colors: string[] }
  /** A formula, written for the top-left cell of the range, that is true for the cells to format. */
  | { id: string; range: string; type: "formula"; formula: string; style: CellStyle }
  | { id: string; range: string; type: "icons"; set: IconSet; reverse?: boolean };

export type IconSet = "3Arrows" | "3TrafficLights1" | "3Symbols2" | "3Flags" | "4Arrows" | "4Rating" | "5Arrows" | "5Quarters";

export type ValidationOp = "between" | "notBetween" | "equal" | "notEqual" | "greaterThan" | "lessThan" | "greaterThanOrEqual" | "lessThanOrEqual";

/** A rule for what can be typed in some cells. */
export interface Validation {
  id: string;
  range: string;
  type: "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom";
  op: ValidationOp;
  /** A value, or "=" and a formula. For lists: "a,b,c" or "=A1:A10". For custom: "=" and a formula. */
  a: string;
  b?: string;
  allowBlank: boolean;
  /** What happens with other entries: refuse them, ask, or just say. */
  strict: "stop" | "warning" | "information";
  errorTitle?: string;
  errorText?: string;
  promptTitle?: string;
  promptText?: string;
}

/** A tiny chart inside one cell. */
export interface Sparkline {
  id: string;
  type: "line" | "column" | "winloss";
  /** The cell it's drawn in. */
  cell: string;
  /** Its numbers, e.g. "B2:G2" (with a sheet name when they're on another sheet). */
  range: string;
  color: string;
}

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
  validations: Validation[];
  sparklines: Sparkline[];
  /** "very" can only be shown again from Excel's own editor, or from this app. */
  hidden?: "hidden" | "very";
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
    validations: [],
    sparklines: [],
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
    validations: s.validations.map((v) => ({ ...v })),
    sparklines: s.sparklines.map((v) => ({ ...v })),
    filter: s.filter ? { ...s.filter, range: { ...s.filter.range }, hidden: { ...s.filter.hidden } } : undefined,
    print: { ...s.print, margins: { ...s.print.margins } },
  };
}

/** A value shown in a cell because a formula in another cell gives several values. */
export interface SpillCell {
  v: Value;
  /** Key of the cell holding the formula. */
  anchor: number;
  area: Range;
}

/** How many formulas deep to follow references before starting again from the deepest one. */
const MAX_DEPTH = 150;

const tidyNumber = (v: number): Value => (Number.isInteger(v) ? v : isFinite(v) ? +v.toPrecision(15) : err("#NUM!"));

/** A repeatable random number for a place in the workbook. */
function noise(seed: number, sheetId: string, row: number, col: number, call: number): number {
  let h = Math.floor(seed * 0xffffffff) ^ 0x9e3779b9;
  const mix = (n: number) => {
    h = Math.imul(h ^ n, 0x85ebca6b);
    h ^= h >>> 13;
    h = Math.imul(h, 0xc2b2ae35);
    h ^= h >>> 16;
  };
  for (let i = 0; i < sheetId.length; i++) mix(sheetId.charCodeAt(i));
  mix(row);
  mix(col + 0x10000);
  mix(call);
  const hi = h >>> 0;
  mix(0x5bd1e995);
  return ((hi >>> 5) * 67108864 + ((h >>> 0) >>> 6)) / 9007199254740992;
}

const spillTest = new Map<string, boolean>();
/** Whether a formula could give several values. */
export function mightSpill(formula: string): boolean {
  let hit = spillTest.get(formula);
  if (hit === undefined) {
    try {
      hit = canSpill(parseFormula(formula));
    } catch {
      hit = false;
    }
    if (spillTest.size > 50000) spillTest.clear();
    spillTest.set(formula, hit);
  }
  return hit;
}

function spillAreas(map: ReadonlyMap<number, SpillCell> | undefined): Set<Range> {
  const out = new Set<Range>();
  if (map) for (const c of map.values()) out.add(c.area);
  return out;
}

function signature(placed: Map<string, Map<number, SpillCell>>): string {
  const parts: string[] = [];
  for (const [id, map] of placed) {
    parts.push(id);
    for (const [k, c] of map) parts.push(`${k}=${c.v instanceof CellError ? c.v.code : typeof c.v === "string" ? JSON.stringify(c.v) : c.v}`);
  }
  return parts.join("|");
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
  /** Things in the opened file that the app can't keep, in plain words. */
  lost: string[] = [];

  private undoStack: Snapshot[] = [];
  private redoStack: Snapshot[] = [];
  private tx: Snapshot | null = null;
  private txDepth = 0;
  /** Called after any change (with the label of the change). */
  onChange: (label: string) => void = () => {};
  /** Supplies the selection to store with undo steps. */
  getSelection: () => unknown = () => undefined;
  onRestoreSelection: (sel: unknown) => void = () => {};

  /** Calculated values: sheet id → cell key → value. */
  private cache = new Map<string, Map<number, Value>>();
  /** Results with several values, by "sheet id:cell key". */
  private arrays = new Map<string, { sheet: Sheet; row: number; col: number; m: Matrix }>();
  /** Where those results are shown: sheet id → cell key → value. */
  private spilled = new Map<string, Map<number, SpillCell>>();
  private spillsReady = false;
  private building = false;
  private depth = 0;
  private sawCircle = false;
  private rangeCache = new Map<string, Matrix | true>();
  private rangeCells = 0;
  /** Random numbers and the time are fixed for each calculation, so every formula sees the same ones. */
  private seed = Math.random();
  private now: number | undefined;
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
    this.rangeCache.clear();
    this.rangeCells = 0;
    this.arrays.clear();
    this.spilled = new Map();
    this.spillsReady = false;
    this.seed = Math.random();
    this.now = undefined;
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

  /** Runs fn as if a cell held something else, then puts it back. Nothing is recorded for undo. */
  tryCell<T>(sheet: Sheet, row: number, col: number, cell: Cell, fn: () => T): T {
    const k = key(row, col);
    const old = sheet.cells.get(k);
    const next = { ...cell };
    if (next.f === undefined) delete next.f;
    if (next.v === undefined || next.v === null) delete next.v;
    sheet.cells.set(k, next);
    this.invalidate();
    try {
      return fn();
    } finally {
      if (old) sheet.cells.set(k, old);
      else sheet.cells.delete(k);
      this.invalidate();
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
    delete next.one;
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
    if (!this.spillsReady && !this.building) this.buildSpills();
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
    for (const a of spillAreas(this.spilled.get(sheet.id))) {
      rows = Math.max(rows, a.r2 + 1);
      cols = Math.max(cols, a.c2 + 1);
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
    for (const a of spillAreas(this.spillMap(sheet))) {
      r2 = Math.max(r2, a.r2);
      c2 = Math.max(c2, a.c2);
    }
    return r2 < 0 ? null : { r1, c1, r2, c2 };
  }

  // ---------- calculation ----------

  /** The value of a cell (formulas calculated). */
  value(sheet: Sheet, row: number, col: number): Value {
    const k = key(row, col);
    const cell = sheet.cells.get(k);
    if (cell?.f === undefined) {
      if (cell?.v !== undefined && cell.v !== null) return cell.v;
      if (!this.spillsReady) this.buildSpills();
      return this.spilled.get(sheet.id)?.get(k)?.v ?? null;
    }
    const hit = this.cache.get(sheet.id)?.get(k);
    if (hit !== undefined) return hit;
    if (!this.spillsReady) {
      this.buildSpills();
      const again = this.cache.get(sheet.id)?.get(k);
      if (again !== undefined) return again;
    }
    return this.depth ? this.compute(sheet, k, row, col, cell) : this.computeFrom(sheet, k, row, col);
  }

  /**
   * Works out a cell from outside any formula. When the formulas behind it go too deep for the call stack
   * (a running balance down thousands of rows), the deep cells are worked out first, one stretch at a time.
   */
  private computeFrom(sheet: Sheet, k: number, row: number, col: number): Value {
    const todo = [{ sheet, k, row, col }];
    const waiting = new Set([`${sheet.id}:${k}`]);
    for (;;) {
      const t = todo[todo.length - 1];
      const cell = t.sheet.cells.get(t.k);
      try {
        const v = this.compute(t.sheet, t.k, t.row, t.col, cell!);
        todo.pop();
        waiting.delete(`${t.sheet.id}:${t.k}`);
        if (!todo.length) return v;
      } catch (e) {
        if (!(e instanceof Defer)) throw e;
        const s = this.sheetById(e.sheetId)!;
        const dk = key(e.row, e.col);
        const id = `${s.id}:${dk}`;
        // Waiting for a cell that is itself waiting: the formulas go round in a circle.
        if (waiting.has(id)) this.remember(s.id, dk, err("#CIRC!", "This formula refers to its own cell, directly or indirectly."));
        else {
          waiting.add(id);
          todo.push({ sheet: s, k: dk, row: e.row, col: e.col });
        }
      }
    }
  }

  private remember(sheetId: string, k: number, v: Value) {
    let m = this.cache.get(sheetId);
    if (!m) this.cache.set(sheetId, (m = new Map()));
    m.set(k, v);
  }

  /** Calculates one formula cell, or throws Defer when the stack is already deep. */
  private compute(sheet: Sheet, k: number, row: number, col: number, cell: Cell): Value {
    const hit = this.cache.get(sheet.id)?.get(k);
    if (hit !== undefined) return hit;
    const ck = `${sheet.id}:${k}`;
    if (this.computing.has(ck)) {
      this.sawCircle = true;
      return err("#CIRC!", "This formula refers to its own cell, directly or indirectly.");
    }
    if (this.depth >= MAX_DEPTH) throw new Defer(sheet.id, row, col);
    this.computing.add(ck);
    this.depth++;
    try {
      const ctx = this.ctx(sheet, row, col);
      if (cell.one) ctx.implicit = true;
      const res = evaluateFormula(cell.f!, ctx);
      let v: Value;
      if (cell.one) v = intersect(res, ctx);
      else {
        v = scalar(res);
        if (res instanceof Matrix && res.width * res.height > 1) {
          const blocked = this.blockedBy(sheet, row, col, res);
          if (blocked) v = err("#SPILL!", blocked);
          else this.arrays.set(ck, { sheet, row, col, m: res });
        } else if (res instanceof Matrix && !res.height) v = err("#CALC!", "The result is empty.");
      }
      // Numbers are stored to 15 significant digits, like Excel, and a reference to an empty cell is 0.
      const out = v === null ? 0 : typeof v === "number" ? tidyNumber(v) : v;
      this.remember(sheet.id, k, out);
      return out;
    } catch (e) {
      if (isStackOverflow(e)) {
        if (this.depth > 1) throw new Defer(sheet.id, row, col);
        const out = err("#NUM!", "The formula is too deeply nested to calculate.");
        this.remember(sheet.id, k, out);
        return out;
      }
      throw e;
    } finally {
      this.depth--;
      this.computing.delete(ck);
    }
  }

  // ---------- spilling ----------

  /** Why an array can't spill from a cell, or null when there is room. */
  private blockedBy(sheet: Sheet, row: number, col: number, m: Matrix): string | null {
    if (row + m.height > MAX_ROWS || col + m.width > MAX_COLS) return "The results would run off the edge of the sheet.";
    const area = { r1: row, c1: col, r2: row + m.height - 1, c2: col + m.width - 1 };
    if (sheet.merges.some((x) => rangesOverlap(x, area))) return "There are merged cells where the results need to go.";
    // Look through whichever is smaller: the area or the cells in use.
    const full = (k: number) => {
      const c = sheet.cells.get(k);
      return !!c && (c.v !== undefined || c.f !== undefined);
    };
    const self = key(row, col);
    if (m.width * m.height <= sheet.cells.size) {
      for (let r = area.r1; r <= area.r2; r++) for (let c = area.c1; c <= area.c2; c++) {
        const k = key(r, c);
        if (k !== self && full(k)) return `Cell ${addr(r, c)} is in the way of the results. Clear it to see them.`;
      }
    } else {
      for (const k of sheet.cells.keys()) {
        const p = unkey(k);
        if (k !== self && inRange(area, p.row, p.col) && full(k)) return `Cell ${addr(p.row, p.col)} is in the way of the results. Clear it to see them.`;
      }
    }
    return null;
  }

  /**
   * Finds every formula that gives several values and places them in the cells around it. Formulas can
   * read each other's results, so this repeats until nothing changes.
   */
  private buildSpills() {
    if (this.building) return;
    this.building = true;
    const depth = this.depth;
    const computing = this.computing;
    // Work from a clean stack even when a formula asked for this.
    this.depth = 0;
    this.computing = new Set();
    try {
      const cells: { sheet: Sheet; k: number }[] = [];
      for (const sheet of this.sheets) for (const [k, c] of sheet.cells) if (c.f !== undefined && !c.one && mightSpill(c.f)) cells.push({ sheet, k });
      if (cells.length) {
        let before = "";
        for (let pass = 0; pass < 8; pass++) {
          this.arrays.clear();
          for (const { sheet, k } of cells) {
            const { row, col } = unkey(k);
            if (this.cache.get(sheet.id)?.get(k) === undefined) this.computeFrom(sheet, k, row, col);
          }
          const placed = new Map<string, Map<number, SpillCell>>();
          const clashes: { sheetId: string; k: number }[] = [];
          for (const { sheet, row, col, m } of this.arrays.values()) {
            let map = placed.get(sheet.id);
            if (!map) placed.set(sheet.id, (map = new Map()));
            const anchor = key(row, col);
            const area = { r1: row, c1: col, r2: row + m.height - 1, c2: col + m.width - 1 };
            let clash = false;
            for (let r = 0; r < m.height && !clash; r++) for (let c = 0; c < m.width; c++) if (map.has(key(row + r, col + c))) { clash = true; break; }
            if (clash) {
              clashes.push({ sheetId: sheet.id, k: anchor });
              continue;
            }
            for (let r = 0; r < m.height; r++) for (let c = 0; c < m.width; c++) {
              const v = m.get(r, c);
              map.set(key(row + r, col + c), { v: v === null ? 0 : typeof v === "number" ? tidyNumber(v) : v, anchor, area });
            }
          }
          const now = signature(placed);
          this.spilled = placed;
          this.usedCache.clear();
          if (now !== before) {
            before = now;
            // Something may have read these cells before they were filled.
            if (pass < 7) {
              this.cache.clear();
              this.rangeCache.clear();
              this.rangeCells = 0;
              continue;
            }
          }
          for (const c of clashes) this.remember(c.sheetId, c.k, err("#SPILL!", "Another formula's results are in the way."));
          break;
        }
      }
      this.spillsReady = true;
    } finally {
      this.building = false;
      this.depth = depth;
      this.computing = computing;
    }
  }

  /** The spilled result that covers a cell: where it starts and the area it fills. */
  spillAt(sheet: Sheet, row: number, col: number): { row: number; col: number; area: Range } | null {
    if (!this.spillsReady) this.buildSpills();
    const s = this.spilled.get(sheet.id)?.get(key(row, col));
    return s ? { ...unkey(s.anchor), area: s.area } : null;
  }

  /** True when a cell shows something: typed content, a formula, or a value spilled from another cell. */
  hasContent(sheet: Sheet, row: number, col: number): boolean {
    const k = key(row, col);
    const c = sheet.cells.get(k);
    if (c && (c.v !== undefined || c.f !== undefined)) return true;
    if (!this.spillsReady) this.buildSpills();
    return !!this.spilled.get(sheet.id)?.has(k);
  }

  /** Cells filled by spilled results on a sheet, or undefined when there are none. */
  spillMap(sheet: Sheet): ReadonlyMap<number, SpillCell> | undefined {
    if (!this.spillsReady) this.buildSpills();
    return this.spilled.get(sheet.id);
  }

  /** The number format of a cell. Spilled values without their own use the format of the formula's cell. */
  numFmt(sheet: Sheet, row: number, col: number): string | undefined {
    const own = this.getCell(sheet, row, col)?.s?.numFmt;
    if (own) return own;
    const s = this.spillMap(sheet)?.get(key(row, col));
    return s ? sheet.cells.get(s.anchor)?.s?.numFmt : undefined;
  }

  /** Evaluates a formula as if it were in the given cell, without storing it. */
  evaluate(formula: string, sheet: Sheet, row = 0, col = 0): Value | Matrix {
    for (;;) {
      try {
        return evaluateFormula(formula, this.ctx(sheet, row, col));
      } catch (e) {
        if (isStackOverflow(e)) return err("#NUM!", "The formula is too deeply nested to calculate.");
        if (!(e instanceof Defer)) throw e;
        const s = this.sheetById(e.sheetId)!;
        this.computeFrom(s, key(e.row, e.col), e.row, e.col);
      }
    }
  }

  private ctx(sheet: Sheet, row: number, col: number): EvalContext {
    let calls = 0;
    const find = (name: string) => (name === sheet.name ? sheet : this.sheetByName(name));
    return {
      sheet: sheet.name,
      row,
      col,
      cell: (name, r, c) => {
        const s = find(name);
        return s ? this.value(s, r, c) : err("#REF!");
      },
      range: (name, r1, c1, r2, c2) => {
        const s = find(name);
        return s ? this.rangeValues(s, r1, c1, r2, c2) : null;
      },
      spill: (name, r, c) => {
        const s = find(name);
        if (!s) return err("#REF!");
        const v = this.value(s, r, c);
        const a = this.arrays.get(`${s.id}:${key(r, c)}`);
        if (isErr(v) && v.code === "#SPILL!") return v;
        if (a) return new Matrix(a.m.rows, { sheet: s.name, r, c });
        return this.getCell(s, r, c)?.f !== undefined ? v : err("#REF!", "Nothing spills from that cell.");
      },
      name: (n) => {
        const def = this.names.get(n.toUpperCase());
        if (def === undefined) return null;
        const ref = parseRefText(def);
        return ref ?? def;
      },
      sheetExists: (n) => n === sheet.name || !!this.sheetByName(n),
      formula: (name, r, c) => {
        const s = find(name);
        return s && this.getCell(s, r, c)?.f;
      },
      rowState: (name, r) => {
        const s = find(name);
        if (!s || !s.hiddenRows.has(r)) return null;
        return s.filter && r > s.filter.range.r1 && r <= s.filter.range.r2 ? "filtered" : "hidden";
      },
      sheetNames: () => this.sheets.map((s) => s.name),
      random: () => noise(this.seed, sheet.id, row, col, calls++),
      now: () => (this.now ??= nowSerial()),
    };
  }

  /** The values in a range. Ranges read more than once (lookup tables, say) are kept until the next change. */
  private rangeValues(s: Sheet, r1: number, c1: number, r2: number, c2: number): Matrix {
    if (!this.spillsReady) this.buildSpills();
    const u = this.used(s);
    const rr2 = Math.min(r2, Math.max(r1, u.rows - 1));
    const cc2 = Math.min(c2, Math.max(c1, u.cols - 1));
    const id = `${s.id}:${r1}:${c1}:${rr2}:${cc2}`;
    const hit = this.rangeCache.get(id);
    if (hit instanceof Matrix) return hit;
    const circle = this.sawCircle;
    this.sawCircle = false;
    const rows: Value[][] = [];
    for (let r = r1; r <= rr2; r++) {
      const line: Value[] = [];
      for (let c = c1; c <= cc2; c++) line.push(this.value(s, r, c));
      rows.push(line);
    }
    const m = new Matrix(rows, { sheet: s.name, r: r1, c: c1 });
    const size = (rr2 - r1 + 1) * (cc2 - c1 + 1);
    if (!this.sawCircle && this.rangeCells + size < 4_000_000) {
      // Keep it the second time it's wanted, so one-off ranges don't take up memory.
      if (hit) this.rangeCells += size;
      this.rangeCache.set(id, hit ? m : true);
    }
    this.sawCircle ||= circle;
    return m;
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
    this.rewriteAll(() => (r) => {
      if (r.sheet !== undefined && r.sheet.toLowerCase() === old.toLowerCase()) r.sheet = name;
      return r;
    });
  }

  deleteSheet(index: number) {
    this.assertTx();
    const [gone] = this.sheets.splice(index, 1);
    this.rewriteAll(() => (r) => (r.sheet !== undefined && r.sheet.toLowerCase() === gone.name.toLowerCase() ? null : r));
    this.active = Math.max(0, Math.min(this.active, this.sheets.length - 1));
    this.showActive();
  }

  duplicateSheet(index: number): Sheet {
    this.assertTx();
    const src = this.sheets[index];
    const copy = cloneSheet(src);
    copy.id = uid("s");
    copy.charts = copy.charts.map((c) => ({ ...c, id: uid("ch") }));
    copy.hidden = undefined;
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

  /** Makes sure the sheet in front isn't a hidden one. */
  showActive() {
    if (!this.sheet?.hidden) return;
    const near = this.sheets.map((s, i) => ({ s, i })).filter((x) => !x.s.hidden).sort((a, b) => Math.abs(a.i - this.active) - Math.abs(b.i - this.active))[0];
    if (near) this.active = near.i;
    else this.sheet.hidden = undefined;
  }

  /**
   * Rewrites the references in everything that has them: formulas, names, conditional formats, data rules,
   * charts and sparklines. fn gets the sheet that holds the reference and returns how to change one.
   */
  private rewriteAll(fn: (holder: Sheet) => (r: RefInfo) => RefInfo | null, nameSheet: Sheet = this.sheets[0]) {
    const lost = (t: string) => t.includes("#REF!");
    for (const s of this.sheets) {
      const change = fn(s);
      const fix = (text: string) => transformRefs(text, change);
      const fixEntry = (text: string) => (text.startsWith("=") ? "=" + fix(text.slice(1)) : text);
      for (const [k, c] of s.cells) {
        if (c.f === undefined) continue;
        const f = fix(c.f);
        if (f !== c.f) s.cells.set(k, { ...c, f });
      }
      s.cond = s.cond.map((c) => {
        const out = { ...c, range: fix(c.range) };
        if (out.type === "formula") out.formula = fix(out.formula);
        if (out.type === "cell") {
          out.a = fixEntry(out.a);
          if (out.b !== undefined) out.b = fixEntry(out.b);
        }
        return out;
      }).filter((c) => !lost(c.range));
      s.validations = s.validations.map((v) => ({ ...v, range: fix(v.range), a: fixEntry(v.a), b: v.b === undefined ? undefined : fixEntry(v.b) })).filter((v) => !lost(v.range));
      s.sparklines = s.sparklines.map((v) => ({ ...v, cell: fix(v.cell), range: fix(v.range) })).filter((v) => !lost(v.cell) && !lost(v.range));
      s.charts = s.charts.map((c) => {
        const series = c.series?.map((x) => ({ ...x, nameRef: x.nameRef && fix(x.nameRef), cats: x.cats && fix(x.cats), vals: fix(x.vals) })).filter((x) => !lost(x.vals));
        return { ...c, range: fix(c.range), ...(series ? { series } : {}) };
      });
    }
    if (nameSheet) for (const [n, d] of this.names) this.names.set(n, transformRefs(d, fn(nameSheet)));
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
    // References to this sheet, wherever they are
    this.adjustRefs(sheet, (r) => {
      if ((isRow && r.kind === "cols") || (!isRow && r.kind === "rows")) return r;
      const out = adjustRange({ r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2 }, isRow, at, delta);
      return out && { ...r, ...out };
    });
  }

  /** Changes every reference to cells on one sheet. */
  private adjustRefs(sheet: Sheet, fn: (r: RefInfo) => RefInfo | null) {
    const name = sheet.name.toLowerCase();
    this.rewriteAll((holder) => (r) => ((r.sheet ?? holder.name).toLowerCase() === name ? fn(r) : r), sheet);
  }

  /** Inserts or deletes a block of cells, moving the cells below it or to its right. References follow. */
  shiftBlock(sheet: Sheet, block: Range, dir: "down" | "right" | "up" | "left") {
    this.assertTx();
    const b = normRange(block);
    const isRow = dir === "down" || dir === "up";
    const size = isRow ? b.r2 - b.r1 + 1 : b.c2 - b.c1 + 1;
    const delta = dir === "down" || dir === "right" ? size : -size;
    const at = isRow ? b.r1 : b.c1;
    /** Whether a range lies wholly within the columns (or rows) that move. */
    const inLane = (r: Range) => (isRow ? r.c1 >= b.c1 && r.c2 <= b.c2 : r.r1 >= b.r1 && r.r2 <= b.r2);
    const cells = new Map<number, Cell>();
    for (const [k, c] of sheet.cells) {
      const { row, col } = unkey(k);
      const here = { r1: row, c1: col, r2: row, c2: col };
      const to = inLane(here) ? adjustRange(here, isRow, at, delta) : here;
      if (to && to.r1 < MAX_ROWS && to.c1 < MAX_COLS) cells.set(key(to.r1, to.c1), c);
    }
    sheet.cells = cells;
    sheet.merges = sheet.merges
      .map((m) => (inLane(m) ? adjustRange(m, isRow, at, delta) : m))
      .filter((m): m is Range => !!m && (m.r1 !== m.r2 || m.c1 !== m.c2));
    this.adjustRefs(sheet, (r) => {
      if (!inLane(r)) return r;
      const out = adjustRange({ r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2 }, isRow, at, delta);
      return out && { ...r, ...out };
    });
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
