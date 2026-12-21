// Changes to the active sheet: typing, formatting, fill, clipboard, rows and columns.
import { MAX_COLS, MAX_ROWS, colName, key, normRange, rangeAddr, rangesOverlap, unkey, type Range } from "./engine/address";
import { fillSeries } from "./engine/fill";
import { formatValue, parseInput, isTextFormat } from "./engine/format";
import { FormulaError, offsetFormula, parseFormula, transformRefs } from "./engine/parser";
import { CellError, isErr, type Value } from "./engine/values";
import type { Cell, CellStyle, Sheet } from "./engine/workbook";
import { S, curRange } from "./state";
import { alertBox, toast } from "./ui/dom";
import { measureCellHeight, measureCellWidth, redraw, scrollToCell } from "./grid/grid";
import { checkEntry } from "./features/validation";
import { expandForMerges, isWholeCols, isWholeRows, selectRange, currentRegion } from "./grid/select";

const wb = () => S.wb;
const sheet = () => S.wb.sheet;

export function tx<T>(label: string, fn: () => T): T {
  return S.wb.transact(label, fn);
}

/** Ranges of the selection trimmed to the used area (for whole rows/columns). */
export function selectedRanges(trim = true): Range[] {
  const used = wb().used(sheet());
  return S.sel.ranges.map((r0) => {
    const r = normRange(r0);
    if (!trim) return r;
    return {
      r1: r.r1,
      c1: r.c1,
      r2: r.r2 === MAX_ROWS - 1 ? Math.max(r.r1, used.rows - 1) : r.r2,
      c2: r.c2 === MAX_COLS - 1 ? Math.max(r.c1, used.cols - 1) : r.c2,
    };
  });
}

export function forEachSelected(fn: (row: number, col: number) => void) {
  const seen = new Set<number>();
  for (const r of selectedRanges()) {
    for (let row = r.r1; row <= r.r2; row++) {
      for (let col = r.c1; col <= r.c2; col++) {
        const k = key(row, col);
        if (seen.has(k)) continue;
        seen.add(k);
        fn(row, col);
      }
    }
  }
}

// ---------- typing ----------

/** Stores what the user typed. Returns false (and explains) if a formula can't be read. */
export function commitInput(row: number, col: number, text: string): boolean {
  const isFormula = text.length > 1 && (text.startsWith("=") || (text.startsWith("+") && /^\+[^+\d]/.test(text)));
  let formula: string | undefined;
  if (isFormula) {
    formula = fixFormula(text.slice(1));
    try {
      parseFormula(formula);
    } catch (e) {
      alertBox("There's a problem with this formula", `${e instanceof FormulaError ? e.message : String(e)}\n\nTip: start with = and check brackets and commas, e.g. =SUM(A1:A10).`);
      return false;
    }
  }
  const targets: { row: number; col: number }[] = [];
  if (row < 0) forEachSelected((r, c) => targets.push({ row: r, col: c }));
  else targets.push({ row, col });
  const origin = row < 0 ? S.sel.active : { row, col };
  const sh = sheet();
  const store = () => tx("Typing", () => {
    for (const t of targets) {
      const cur = wb().getCell(sh, t.row, t.col);
      if (formula !== undefined) {
        const f = offsetFormula(formula, t.row - origin.row, t.col - origin.col);
        wb().setContent(sh, t.row, t.col, null, f, guessFormulaFormat(f, cur));
      } else if (isTextFormat(cur?.s?.numFmt)) {
        wb().setContent(sh, t.row, t.col, text === "" ? null : text);
      } else {
        const p = parseInput(text, S.settings.currencySymbol);
        wb().setContent(sh, t.row, t.col, p.value, undefined, p.format);
      }
      // Grow the row for wrapped or multi-line text.
      const cell = wb().getCell(sh, t.row, t.col);
      if (cell && (cell.s?.wrap || text.includes("\n")) && !sh.rowHeights.has(t.row)) {
        if (text.includes("\n") && !cell.s?.wrap) wb().patchCell(sh, t.row, t.col, { s: { ...cell.s, wrap: true } });
        autofitRows([t.row], true);
      }
    }
  });
  if (text !== "") {
    // Refuse entries that break a data rule before anything changes.
    for (const t of targets) {
      const f = formula === undefined ? undefined : offsetFormula(formula, t.row - origin.row, t.col - origin.col);
      const v = f !== undefined ? undefined : isTextFormat(wb().getCell(sh, t.row, t.col)?.s?.numFmt) ? text : parseInput(text, S.settings.currencySymbol).value;
      const answer = checkEntry(t.row, t.col, { ...(f !== undefined ? { f } : { v: v ?? undefined }) }, store);
      if (answer === "refused") return false;
      if (answer === "asking") return true;
    }
  }
  store();
  return true;
}

/** Closes brackets the user forgot, like Excel offers to. */
function fixFormula(f: string): string {
  let depth = 0;
  let q = false;
  for (const ch of f) {
    if (ch === '"') q = !q;
    else if (!q && ch === "(") depth++;
    else if (!q && ch === ")") depth--;
  }
  return depth > 0 ? f + ")".repeat(depth) : f;
}

/** A date or currency format for a new formula that clearly returns one. */
function guessFormulaFormat(f: string, cur: Cell | undefined): string | undefined {
  if (cur?.s?.numFmt) return undefined;
  const up = f.toUpperCase();
  if (/^(TODAY|DATE|EDATE|EOMONTH|WORKDAY|DATEVALUE)\(/.test(up)) return "dd/mm/yyyy";
  if (/^NOW\(/.test(up)) return "dd/mm/yyyy hh:mm";
  if (/^(TIME|TIMEVALUE)\(/.test(up)) return "hh:mm";
  if (/^PMT\(/.test(up)) return `${S.settings.currencySymbol}#,##0.00;[Red]-${S.settings.currencySymbol}#,##0.00`;
  return undefined;
}

// ---------- formatting ----------

export function applyStyle(label: string, fn: (s: CellStyle, row: number, col: number) => CellStyle) {
  tx(label, () => {
    for (const r of S.sel.ranges) wb().styleRange(sheet(), r, fn);
  });
}

export function setStyle(patch: Partial<CellStyle>, label = "Format") {
  tx(label, () => {
    applyStyle(label, (s) => ({ ...s, ...patch }));
    // Like Excel, rows grow to fit a bigger font (they don't shrink back on their own).
    if ("size" in patch || "font" in patch) growRowsToFit();
  });
}

function growRowsToFit() {
  const sh = sheet();
  const used = wb().used(sh);
  const rows = new Set<number>();
  for (const r of selectedRanges()) for (let row = r.r1; row <= Math.min(r.r2, r.r1 + 500); row++) rows.add(row);
  for (const r of rows) {
    let need = 0;
    for (let c = 0; c < used.cols; c++) {
      const cell = sh.cells.get(key(r, c));
      if (!cell?.s?.size && !cell?.s?.font) continue;
      need = Math.max(need, measureCellHeight({ ...cell, s: { ...cell.s, wrap: false } }, wb().value(sh, r, c), sh.colWidths.get(c) ?? sh.defaultColWidth));
    }
    if (need > (sh.rowHeights.get(r) ?? sh.defaultRowHeight)) sh.rowHeights.set(r, Math.min(400, need));
  }
}

/** Toggles a yes/no style based on the active cell. */
export function toggleStyle(prop: "bold" | "italic" | "underline" | "strike" | "wrap") {
  const a = S.sel.active;
  const on = !wb().getCell(sheet(), a.row, a.col)?.s?.[prop];
  setStyle({ [prop]: on || undefined } as Partial<CellStyle>, prop[0].toUpperCase() + prop.slice(1));
  if (prop === "wrap") {
    const rows = new Set<number>();
    forEachSelected((r) => rows.add(r));
    tx("Wrap Text", () => autofitRows([...rows], true));
  }
}

export function activeStyle(): CellStyle {
  const a = S.sel.active;
  return wb().getCell(sheet(), a.row, a.col)?.s ?? {};
}

export type BorderPreset = "all" | "outside" | "thickOutside" | "bottom" | "top" | "left" | "right" | "none" | "doubleBottom" | "thickBottom" | "inside";

export function applyBorders(preset: BorderPreset, color = "#000000") {
  tx("Borders", () => {
    for (const r0 of selectedRanges()) {
      const r = r0;
      wb().styleRange(sheet(), r, (s, row, col) => {
        const b = { ...(s.border ?? {}) };
        const thin = { style: "thin" as const, color };
        const edge = { top: row === r.r1, bottom: row === r.r2, left: col === r.c1, right: col === r.c2 };
        switch (preset) {
          case "none":
            return { ...s, border: undefined };
          case "all":
            return { ...s, border: { top: thin, bottom: thin, left: thin, right: thin } };
          case "inside":
            if (!edge.top) b.top = thin;
            if (!edge.bottom) b.bottom = thin;
            if (!edge.left) b.left = thin;
            if (!edge.right) b.right = thin;
            break;
          case "outside":
          case "thickOutside": {
            const side = preset === "outside" ? thin : { style: "medium" as const, color };
            if (edge.top) b.top = side;
            if (edge.bottom) b.bottom = side;
            if (edge.left) b.left = side;
            if (edge.right) b.right = side;
            break;
          }
          case "bottom":
          case "doubleBottom":
          case "thickBottom":
            if (edge.bottom) b.bottom = preset === "bottom" ? thin : preset === "doubleBottom" ? { style: "double", color } : { style: "medium", color };
            break;
          case "top":
            if (edge.top) b.top = thin;
            break;
          case "left":
            if (edge.left) b.left = thin;
            break;
          case "right":
            if (edge.right) b.right = thin;
            break;
        }
        return { ...s, border: b };
      });
    }
  });
}

export function mergeCells(mode: "center" | "across" | "merge" | "unmerge") {
  const ranges = selectedRanges();
  tx(mode === "unmerge" ? "Unmerge Cells" : "Merge Cells", () => {
    const sh = sheet();
    for (const r of ranges) {
      sh.merges = sh.merges.filter((m) => !rangesOverlap(m, r));
      if (mode === "unmerge") continue;
      const rows = mode === "across" ? Array.from({ length: r.r2 - r.r1 + 1 }, (_, i) => ({ ...r, r1: r.r1 + i, r2: r.r1 + i })) : [r];
      for (const m of rows) {
        if (m.r1 === m.r2 && m.c1 === m.c2) continue;
        // Keep only the top-left value, like Excel.
        for (let row = m.r1; row <= m.r2; row++) for (let col = m.c1; col <= m.c2; col++) {
          if (row === m.r1 && col === m.c1) continue;
          const c = wb().getCell(sh, row, col);
          if (c && (c.v !== undefined || c.f !== undefined)) wb().setCell(sh, row, col, { s: c.s });
        }
        sh.merges.push(m);
        if (mode === "center" || mode === "across") {
          const c = wb().getCell(sh, m.r1, m.c1);
          wb().setCell(sh, m.r1, m.c1, { ...c, s: { ...(c?.s ?? {}), align: "center" } });
        }
      }
    }
  });
  const r = curRange();
  selectRange(expandForMerges(r));
}

// ---------- clearing ----------

export function clear(what: "contents" | "formats" | "all" | "notes" | "links") {
  tx(what === "contents" ? "Clear Contents" : "Clear", () => {
    forEachSelected((row, col) => {
      const c = wb().getCell(sheet(), row, col);
      if (!c) return;
      if (what === "all") wb().setCell(sheet(), row, col, undefined);
      else if (what === "contents") wb().setCell(sheet(), row, col, { ...c, v: undefined, f: undefined });
      else if (what === "formats") wb().setCell(sheet(), row, col, { ...c, s: undefined });
      else if (what === "notes") wb().setCell(sheet(), row, col, { ...c, note: undefined });
      else wb().setCell(sheet(), row, col, { ...c, link: undefined });
    });
    if (what === "all" || what === "formats") {
      const sh = sheet();
      for (const r of selectedRanges()) sh.merges = sh.merges.filter((m) => !rangesOverlap(m, r));
    }
  });
}

// ---------- rows and columns ----------

export function insertRowsOrCols(axis: "row" | "col", before = true) {
  const r = normRange(curRange());
  const count = axis === "row" ? r.r2 - r.r1 + 1 : r.c2 - r.c1 + 1;
  const at = axis === "row" ? (before ? r.r1 : r.r2 + 1) : before ? r.c1 : r.c2 + 1;
  if (axis === "row" && count >= MAX_ROWS) return toast("Select the rows to insert above.");
  if (axis === "col" && count >= MAX_COLS) return toast("Select the columns to insert to the left of.");
  tx(axis === "row" ? "Insert Rows" : "Insert Columns", () => {
    if (axis === "row") wb().insertRows(sheet(), at, count);
    else wb().insertCols(sheet(), at, count);
  });
}

export function deleteRowsOrCols(axis: "row" | "col") {
  const ranges = S.sel.ranges.map(normRange).sort((a, b) => (axis === "row" ? b.r1 - a.r1 : b.c1 - a.c1));
  tx(axis === "row" ? "Delete Rows" : "Delete Columns", () => {
    for (const r of ranges) {
      if (axis === "row") wb().deleteRows(sheet(), r.r1, r.r2 - r.r1 + 1);
      else wb().deleteCols(sheet(), r.c1, r.c2 - r.c1 + 1);
    }
  });
  const r = normRange(curRange());
  S.sel = { active: { row: r.r1, col: r.c1 }, ranges: [r] };
  S.refresh();
}

function selectedIndices(axis: "row" | "col"): number[] {
  const out = new Set<number>();
  for (const r of S.sel.ranges.map(normRange)) {
    const [a, b] = axis === "row" ? [r.r1, r.r2] : [r.c1, r.c2];
    for (let i = a; i <= Math.min(b, a + 20000); i++) out.add(i);
  }
  return [...out];
}

export function setSize(axis: "row" | "col", indices: number[], px: number) {
  tx(axis === "col" ? "Column Width" : "Row Height", () => {
    const sh = sheet();
    for (const i of indices) {
      if (axis === "col") {
        if (px <= 0) sh.hiddenCols.add(i);
        else {
          sh.colWidths.set(i, px);
          sh.hiddenCols.delete(i);
        }
      } else if (px <= 0) sh.hiddenRows.add(i);
      else {
        sh.rowHeights.set(i, px);
        sh.hiddenRows.delete(i);
      }
    }
  });
}

export function setSelectedSize(axis: "row" | "col", px: number) {
  setSize(axis, selectedIndices(axis), px);
}

export function hideSelected(axis: "row" | "col", hide: boolean) {
  const idx = selectedIndices(axis);
  tx(hide ? "Hide" : "Unhide", () => {
    const set = axis === "row" ? sheet().hiddenRows : sheet().hiddenCols;
    if (hide) idx.forEach((i) => set.add(i));
    else {
      // Unhide also reveals hidden items just outside a single selected one.
      const lo = Math.min(...idx) - 1;
      const hi = Math.max(...idx) + 1;
      for (let i = Math.max(0, lo); i <= hi; i++) set.delete(i);
      idx.forEach((i) => set.delete(i));
    }
  });
}

export function autofitCols(cols: number[], inTx = false) {
  const run = () => {
    const sh = sheet();
    const used = wb().used(sh);
    for (const c of cols) {
      let w = 0;
      for (let r = 0; r < used.rows; r++) {
        if (!wb().hasContent(sh, r, c) || wb().mergeAt(sh, r, c)) continue;
        const cell = sh.cells.get(key(r, c)) ?? {};
        w = Math.max(w, measureCellWidth({ ...cell, s: { ...cell.s, numFmt: wb().numFmt(sh, r, c) } }, wb().value(sh, r, c)));
      }
      if (w) sh.colWidths.set(c, Math.min(800, Math.max(20, w)));
      else sh.colWidths.delete(c);
    }
  };
  if (inTx) run();
  else tx("AutoFit Column Width", run);
}

export function autofitRows(rows: number[], inTx = false) {
  const run = () => {
    const sh = sheet();
    const used = wb().used(sh);
    for (const r of rows) {
      let hgt = 0;
      for (let c = 0; c < used.cols; c++) {
        const cell = sh.cells.get(key(r, c));
        if (!cell) continue;
        const w = (sh.colWidths.get(c) ?? sh.defaultColWidth);
        hgt = Math.max(hgt, measureCellHeight(cell, wb().value(sh, r, c), w));
      }
      if (hgt > sh.defaultRowHeight) sh.rowHeights.set(r, Math.min(400, hgt));
      else sh.rowHeights.delete(r);
    }
  };
  if (inTx) run();
  else tx("AutoFit Row Height", run);
}

export function autofitSelection(axis: "row" | "col") {
  if (axis === "col") autofitCols(selectedIndices("col"));
  else autofitRows(selectedIndices("row"));
}

// ---------- fill ----------

export function fill(from: Range, to: Range) {
  const f = normRange(from);
  const t = normRange(to);
  const down = t.r2 > f.r2;
  const up = t.r1 < f.r1;
  const right = t.c2 > f.c2;
  const left = t.c1 < f.c1;
  if (!down && !up && !right && !left) {
    // Dragging back inside the selection clears the cells left behind.
    return;
  }
  tx("AutoFill", () => {
    const sh = sheet();
    if (down || up) {
      for (let c = f.c1; c <= f.c2; c++) {
        let src = [];
        for (let r = f.r1; r <= f.r2; r++) src.push(wb().getCell(sh, r, c));
        const count = down ? t.r2 - f.r2 : f.r1 - t.r1;
        if (up) src = src.reverse();
        const out = fillSeries(src, count, { dr: up ? -1 : 1, dc: 0 });
        out.forEach((cell, i) => wb().setCell(sh, down ? f.r2 + 1 + i : f.r1 - 1 - i, c, cell));
      }
    } else {
      for (let r = f.r1; r <= f.r2; r++) {
        let src = [];
        for (let c = f.c1; c <= f.c2; c++) src.push(wb().getCell(sh, r, c));
        const count = right ? t.c2 - f.c2 : f.c1 - t.c1;
        if (left) src = src.reverse();
        const out = fillSeries(src, count, { dr: 0, dc: left ? -1 : 1 });
        out.forEach((cell, i) => wb().setCell(sh, r, right ? f.c2 + 1 + i : f.c1 - 1 - i, cell));
      }
    }
  });
  selectRange(t, S.sel.active);
}

/** Ctrl+D / Ctrl+R: copy the top row (or left column) across the selection. */
export function fillDownRight(dir: "down" | "right") {
  const r = normRange(curRange());
  tx(dir === "down" ? "Fill Down" : "Fill Right", () => {
    const sh = sheet();
    if (dir === "down") {
      const srcRow = r.r1 === r.r2 ? r.r1 - 1 : r.r1;
      if (srcRow < 0) return;
      for (let c = r.c1; c <= r.c2; c++) {
        const src = wb().getCell(sh, srcRow, c);
        for (let row = srcRow + 1; row <= r.r2; row++) wb().setCell(sh, row, c, src?.f !== undefined ? { ...src, f: offsetFormula(src.f, row - srcRow, 0) } : src);
      }
    } else {
      const srcCol = r.c1 === r.c2 ? r.c1 - 1 : r.c1;
      if (srcCol < 0) return;
      for (let row = r.r1; row <= r.r2; row++) {
        const src = wb().getCell(sh, row, srcCol);
        for (let c = srcCol + 1; c <= r.c2; c++) wb().setCell(sh, row, c, src?.f !== undefined ? { ...src, f: offsetFormula(src.f, 0, c - srcCol) } : src);
      }
    }
  });
}

// ---------- AutoSum ----------

export function autoSum(fn = "SUM") {
  const sh = sheet();
  const r = normRange(curRange());
  const isNum = (row: number, col: number) => typeof wb().value(sh, row, col) === "number";
  if (r.r1 === r.r2 && r.c1 === r.c2) {
    // Single cell: sum the numbers above, or to the left.
    const { row, col } = S.sel.active;
    let top = row - 1;
    while (top >= 0 && !isNum(top, col) && top > row - 2) top--;
    let start = top;
    while (start - 1 >= 0 && isNum(start - 1, col)) start--;
    let range: Range | null = null;
    if (top >= 0 && isNum(top, col)) range = { r1: start, c1: col, r2: top, c2: col };
    else {
      let lft = col - 1;
      let s2 = lft;
      while (s2 - 1 >= 0 && isNum(row, s2 - 1)) s2--;
      if (lft >= 0 && isNum(row, lft)) range = { r1: row, c1: s2, r2: row, c2: lft };
    }
    import("./grid/editor").then((m) => {
      m.startEdit(`=${fn}(${range ? rangeAddr(range) : ""})`, "enter");
    });
    return;
  }
  // A range: put totals below each column (or right of each row when one row is selected).
  tx("AutoSum", () => {
    if (r.r1 === r.r2) {
      wb().setContent(sh, r.r1, r.c2 + 1, null, `${fn}(${rangeAddr(r)})`);
    } else {
      for (let c = r.c1; c <= r.c2; c++) {
        const lastEmpty = !wb().hasContent(sh, r.r2, c);
        const targetRow = lastEmpty ? r.r2 : r.r2 + 1;
        const src = { r1: r.r1, c1: c, r2: targetRow - 1, c2: c };
        wb().setContent(sh, targetRow, c, null, `${fn}(${rangeAddr(src)})`);
      }
    }
  });
}

// ---------- clipboard ----------

interface ClipData {
  sheetId: string;
  range: Range;
  cells: (Cell | undefined)[][];
  /** What the cells showed when they were copied. */
  values: Value[][];
  text: string;
  cut: boolean;
  colWidths: (number | undefined)[];
}

let clipData: ClipData | null = null;

function tsvEscape(s: string) {
  return /[\t\n"]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

function htmlEscape(s: string) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/** Copies (or cuts) the selection. Writes TSV and an HTML table to the system clipboard. */
export function copySelection(cut: boolean, e?: ClipboardEvent) {
  if (S.sel.ranges.length > 1) {
    toast("That command can't be used on multiple selections.");
    return;
  }
  const r = selectedRanges()[0];
  const sh = sheet();
  const cells: (Cell | undefined)[][] = [];
  const values: Value[][] = [];
  const lines: string[] = [];
  let html = `<table style="border-collapse:collapse">`;
  for (let row = r.r1; row <= r.r2; row++) {
    if (sh.hiddenRows.has(row) && !cut) continue;
    const line: (Cell | undefined)[] = [];
    const vals: Value[] = [];
    const texts: string[] = [];
    html += "<tr>";
    for (let col = r.c1; col <= r.c2; col++) {
      let c = wb().getCell(sh, row, col);
      const v = wb().value(sh, row, col);
      const fmt = wb().numFmt(sh, row, col);
      const from = c?.f === undefined && c?.v === undefined ? wb().spillAt(sh, row, col) : null;
      // A value that came from a formula outside the copied block is copied as a value.
      if (from && !cut && (from.row < r.r1 || from.col < r.c1)) c = { ...c, v: v instanceof CellError ? v.code : v, s: fmt ? { ...c?.s, numFmt: fmt } : c?.s };
      line.push(c);
      vals.push(v);
      const t = formatValue(v, fmt).text;
      texts.push(tsvEscape(t));
      const st = c?.s;
      const css = [st?.bold && "font-weight:bold", st?.italic && "font-style:italic", st?.color && `color:${st.color}`, st?.fill && `background:${st.fill}`, st?.align && `text-align:${st.align}`].filter(Boolean).join(";");
      html += `<td${css ? ` style="${css}"` : ""}>${htmlEscape(t)}</td>`;
    }
    html += "</tr>";
    cells.push(line);
    values.push(vals);
    lines.push(texts.join("\t"));
  }
  html += "</table>";
  const text = lines.join("\r\n") + "\r\n";
  clipData = { sheetId: sh.id, range: r, cells, values, text, cut, colWidths: Array.from({ length: r.c2 - r.c1 + 1 }, (_, i) => sh.colWidths.get(r.c1 + i)) };
  S.clip = { sheetId: sh.id, range: r, cut };
  if (e?.clipboardData) {
    e.clipboardData.setData("text/plain", text);
    e.clipboardData.setData("text/html", html);
    e.preventDefault();
  } else {
    navigator.clipboard.write([new ClipboardItem({ "text/plain": new Blob([text], { type: "text/plain" }), "text/html": new Blob([html], { type: "text/html" }) })]).catch(() => navigator.clipboard.writeText(text));
  }
  redraw();
}

export type PasteMode = "all" | "values" | "formulas" | "formats" | "transpose" | "noBorders" | "widths";

export async function paste(mode: PasteMode = "all", e?: ClipboardEvent) {
  let text = "";
  let html = "";
  if (e?.clipboardData) {
    text = e.clipboardData.getData("text/plain");
    html = e.clipboardData.getData("text/html");
    e.preventDefault();
  } else {
    try {
      const items = await navigator.clipboard.read();
      for (const it of items) {
        if (it.types.includes("text/plain")) text = await (await it.getType("text/plain")).text();
        if (it.types.includes("text/html")) html = await (await it.getType("text/html")).text();
      }
    } catch {
      text = await navigator.clipboard.readText().catch(() => "");
    }
  }
  const norm = (s: string) => s.replace(/\r\n/g, "\n").replace(/\n$/, "");
  if (clipData && norm(text) === norm(clipData.text)) pasteInternal(clipData, mode);
  else if (text || html) pasteExternal(text, html, mode);
}

function pasteInternal(c: ClipData, mode: PasteMode) {
  const sh = sheet();
  const dest = normRange(curRange());
  const h = c.cells.length;
  const w = c.cells[0]?.length ?? 0;
  // Paste repeats the copied block to fill a larger selection that's a whole multiple.
  const reps = mode !== "transpose" && (dest.r2 - dest.r1 + 1) % h === 0 && (dest.c2 - dest.c1 + 1) % w === 0 ? { r: (dest.r2 - dest.r1 + 1) / h, c: (dest.c2 - dest.c1 + 1) / w } : { r: 1, c: 1 };
  const srcSheet = wb().sheetById(c.sheetId);
  tx(c.cut ? "Cut" : "Paste", () => {
    if (c.cut && srcSheet) {
      for (let r = 0; r < h; r++) for (let col = 0; col < w; col++) wb().setCell(srcSheet, c.range.r1 + r, c.range.c1 + col, undefined);
    }
    for (let rr = 0; rr < reps.r; rr++) for (let rc = 0; rc < reps.c; rc++) {
      for (let r = 0; r < h; r++) {
        for (let col = 0; col < w; col++) {
          const src = c.cells[r][col];
          const tr = mode === "transpose" ? col : r;
          const tc = mode === "transpose" ? r : col;
          const row = dest.r1 + rr * h + tr;
          const cc = dest.c1 + rc * w + tc;
          if (row >= MAX_ROWS || cc >= MAX_COLS) continue;
          const cur = wb().getCell(sh, row, cc);
          const dr = row - (c.range.r1 + r);
          const dc = cc - (c.range.c1 + col);
          let next: Cell | undefined;
          const moved = src?.f !== undefined ? (c.cut ? src.f : offsetFormula(src.f, dr, dc)) : undefined;
          switch (mode) {
            case "values": {
              const v = c.values[r][col];
              next = { ...cur, v: v instanceof CellError ? v.code : v, f: undefined };
              break;
            }
            case "formulas":
              next = { ...cur, v: src?.v, f: moved };
              break;
            case "formats":
              next = { ...cur, s: src?.s };
              break;
            case "noBorders":
              next = src ? { ...src, f: moved, s: src.s ? { ...src.s, border: undefined } : undefined } : undefined;
              break;
            default:
              next = src ? { ...src, f: moved } : undefined;
          }
          wb().setCell(sh, row, cc, next);
        }
      }
    }
    if (mode === "widths" || (mode === "all" && reps.r === 1 && c.range.r1 === 0 && c.range.r2 >= MAX_ROWS - 1)) {
      c.colWidths.forEach((cw, i) => { if (cw) sh.colWidths.set(dest.c1 + i, cw); });
    }
    if (c.cut && srcSheet) {
      // References to the moved cells follow them.
      const dr = dest.r1 - c.range.r1;
      const dc = dest.c1 - c.range.c1;
      for (const s of wb().sheets) {
        for (const [k, cell] of s.cells) {
          if (cell.f === undefined) continue;
          const f = transformRefs(cell.f, (ref) => {
            const target = ref.sheet ?? s.name;
            if (target.toLowerCase() !== srcSheet.name.toLowerCase()) return ref;
            if (ref.r1 >= c.range.r1 && ref.r2 <= c.range.r2 && ref.c1 >= c.range.c1 && ref.c2 <= c.range.c2) {
              return { ...ref, r1: ref.r1 + dr, r2: ref.r2 + dr, c1: ref.c1 + dc, c2: ref.c2 + dc, sheet: srcSheet !== sh ? sh.name : ref.sheet };
            }
            return ref;
          });
          if (f !== cell.f) s.cells.set(k, { ...cell, f });
        }
      }
    }
  });
  const pastedH = mode === "transpose" ? w : h * reps.r;
  const pastedW = mode === "transpose" ? h : w * reps.c;
  selectRange({ r1: dest.r1, c1: dest.c1, r2: dest.r1 + pastedH - 1, c2: dest.c1 + pastedW - 1 });
  if (c.cut) {
    clipData = null;
    S.clip = null;
  }
}

/** Splits tab-separated text, honouring quoted cells with tabs or line breaks. */
export function parseDelimited(text: string, delim: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          cell += '"';
          i++;
        } else q = false;
      } else cell += ch;
    } else if (ch === '"' && cell === "") q = true;
    else if (ch === delim) {
      row.push(cell);
      cell = "";
    } else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else cell += ch;
  }
  if (cell !== "" || row.length) {
    row.push(cell);
    rows.push(row);
  }
  return rows;
}

function pasteExternal(text: string, html: string, mode: PasteMode) {
  let grid: { text: string; style?: CellStyle }[][] = [];
  if (html && /<table/i.test(html)) {
    const doc = new DOMParser().parseFromString(html, "text/html");
    const table = doc.querySelector("table");
    if (table) {
      grid = [...table.querySelectorAll("tr")].map((tr) =>
        [...tr.querySelectorAll("td,th")].flatMap((td) => {
          const el = td as HTMLElement;
          const st: CellStyle = {};
          const fw = el.style.fontWeight;
          if (td.tagName === "TH" || fw === "bold" || +fw >= 600 || el.querySelector("b,strong")) st.bold = true;
          if (el.style.fontStyle === "italic" || el.querySelector("i,em")) st.italic = true;
          const span = Math.min(50, parseInt(el.getAttribute("colspan") ?? "1", 10) || 1);
          const cellText = (el.innerText || el.textContent || "").replace(/\u00a0/g, " ").trim();
          return [{ text: cellText, style: Object.keys(st).length ? st : undefined }, ...Array.from({ length: span - 1 }, () => ({ text: "" }))];
        }),
      );
    }
  }
  if (!grid.length) grid = parseDelimited(text.replace(/\r?\n$/, ""), "\t").map((r) => r.map((t) => ({ text: t })));
  if (!grid.length) return;
  if (mode === "transpose") grid = Array.from({ length: Math.max(...grid.map((r) => r.length)) }, (_, c) => grid.map((r) => r[c] ?? { text: "" }));
  const dest = normRange(curRange());
  const sh = sheet();
  tx("Paste", () => {
    grid.forEach((line, r) => line.forEach((cell, c) => {
      const row = dest.r1 + r;
      const col = dest.c1 + c;
      if (row >= MAX_ROWS || col >= MAX_COLS) return;
      if (cell.text.startsWith("=") && mode !== "values") {
        wb().setContent(sh, row, col, null, cell.text.slice(1));
      } else {
        const p = parseInput(cell.text, S.settings.currencySymbol);
        wb().setContent(sh, row, col, p.value, undefined, p.format);
      }
      if (cell.style && mode === "all") {
        const cur = wb().getCell(sh, row, col);
        wb().setCell(sh, row, col, { ...cur, s: { ...(cur?.s ?? {}), ...cell.style } });
      }
    }));
  });
  selectRange({ r1: dest.r1, c1: dest.c1, r2: dest.r1 + grid.length - 1, c2: dest.c1 + Math.max(...grid.map((r) => r.length)) - 1 });
}

export function cancelClipboard() {
  if (S.clip) {
    S.clip = null;
    redraw();
  }
}

// ---------- sort, filter, duplicates ----------

/** The range to sort or filter: the selection, or the data around the active cell. */
export function dataRange(): Range | null {
  const r = normRange(curRange());
  if (!(r.r1 === r.r2 && r.c1 === r.c2) && !isWholeCols(r) && !isWholeRows(r)) return r;
  if (isWholeCols(r) || isWholeRows(r)) {
    const used = wb().used(sheet());
    return { r1: isWholeCols(r) ? 0 : r.r1, c1: isWholeRows(r) ? 0 : r.c1, r2: isWholeCols(r) ? used.rows - 1 : r.r2, c2: isWholeRows(r) ? used.cols - 1 : r.c2 };
  }
  return currentRegion(r.r1, r.c1);
}

/** Guesses whether the first row of a range is a header (text above numbers, or bold). */
export function hasHeaderRow(r: Range): boolean {
  if (r.r2 <= r.r1) return false;
  const sh = sheet();
  let headerish = 0;
  let total = 0;
  for (let c = r.c1; c <= r.c2; c++) {
    const top = wb().value(sh, r.r1, c);
    const next = wb().value(sh, r.r1 + 1, c);
    if (top === null) continue;
    total++;
    const bold = wb().getCell(sh, r.r1, c)?.s?.bold;
    if (typeof top === "string" && (typeof next !== "string" || bold)) headerish++;
  }
  return total > 0 && headerish / total >= 0.5;
}

export function sortBy(desc: boolean, keys?: { col: number; desc: boolean }[], header?: boolean) {
  const r = dataRange();
  if (!r) return toast("Select a cell in your data first.");
  const hdr = header ?? hasHeaderRow(r);
  const col = Math.max(r.c1, Math.min(r.c2, S.sel.active.col));
  tx("Sort", () => wb().sortRange(sheet(), r, keys ?? [{ col, desc }], hdr));
  selectRange(r, S.sel.active);
}

export function removeDuplicates() {
  const r = dataRange();
  if (!r) return toast("Select a cell in your data first.");
  const hdr = hasHeaderRow(r);
  const sh = sheet();
  const seen = new Set<string>();
  const keep: (Cell | undefined)[][] = [];
  let removed = 0;
  for (let row = r.r1 + (hdr ? 1 : 0); row <= r.r2; row++) {
    const vals: Value[] = [];
    const cells: (Cell | undefined)[] = [];
    for (let c = r.c1; c <= r.c2; c++) {
      vals.push(wb().value(sh, row, c));
      cells.push(wb().getCell(sh, row, c));
    }
    const k = JSON.stringify(vals.map((v) => (typeof v === "string" ? v.toLowerCase() : isErr(v) ? v.code : v)));
    if (seen.has(k)) removed++;
    else {
      seen.add(k);
      keep.push(cells);
    }
  }
  if (!removed) return toast("No duplicate values found.");
  tx("Remove Duplicates", () => {
    const start = r.r1 + (hdr ? 1 : 0);
    for (let i = 0; i <= r.r2 - start; i++) {
      for (let c = r.c1; c <= r.c2; c++) wb().setCell(sh, start + i, c, keep[i]?.[c - r.c1]);
    }
  });
  toast(`${removed} duplicate value${removed === 1 ? "" : "s"} removed; ${keep.length} unique value${keep.length === 1 ? "" : "s"} remain.`, 4000);
}

/** Splits text in the selected column into several columns. */
export function textToColumns(delim: string) {
  const r = normRange(curRange());
  const sh = sheet();
  const used = wb().used(sh);
  const r2 = Math.min(r.r2, used.rows - 1);
  tx("Text to Columns", () => {
    for (let row = r.r1; row <= r2; row++) {
      const v = wb().value(sh, row, r.c1);
      if (typeof v !== "string") continue;
      const parts = delim === " " ? v.trim().split(/\s+/) : parseDelimited(v, delim)[0] ?? [v];
      parts.forEach((p, i) => {
        const parsed = parseInput(p.trim(), S.settings.currencySymbol);
        wb().setContent(sh, row, r.c1 + i, parsed.value, undefined, parsed.format);
      });
    }
  });
}

// ---------- freeze panes ----------

export function freeze(mode: "panes" | "row" | "col" | "none") {
  tx("Freeze Panes", () => {
    const sh = sheet();
    if (mode === "none") sh.freeze = { rows: 0, cols: 0 };
    else if (mode === "row") sh.freeze = { rows: 1, cols: 0 };
    else if (mode === "col") sh.freeze = { rows: 0, cols: 1 };
    else {
      const { row, col } = S.sel.active;
      if (sh.freeze.rows || sh.freeze.cols) sh.freeze = { rows: 0, cols: 0 };
      else sh.freeze = { rows: row, cols: col };
    }
  });
  import("./grid/grid").then((m) => m.scrollToTop());
}

// ---------- statistics for the status bar ----------

export function selectionStats(): { sum: number; count: number; numCount: number; avg: number; min: number; max: number } | null {
  const ranges = selectedRanges();
  const single = ranges.length === 1 && ranges[0].r1 === ranges[0].r2 && ranges[0].c1 === ranges[0].c2;
  if (single) return null;
  let sum = 0, count = 0, numCount = 0, min = Infinity, max = -Infinity;
  let cells = 0;
  const sh = sheet();
  for (const r of ranges) {
    // Walk stored cells only, which is fast for whole columns.
    if ((r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1) > 20000) {
      for (const k of sh.cells.keys()) {
        const { row, col } = unkey(k);
        if (row < r.r1 || row > r.r2 || col < r.c1 || col > r.c2) continue;
        tally(wb().value(sh, row, col));
      }
      for (const [k, x] of wb().spillMap(sh) ?? []) {
        const { row, col } = unkey(k);
        if (k !== x.anchor && !sh.cells.has(k) && row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2) tally(x.v);
      }
      continue;
    }
    for (let row = r.r1; row <= r.r2; row++) {
      if (sh.hiddenRows.has(row)) continue;
      for (let col = r.c1; col <= r.c2; col++) {
        if (++cells > 200000) break;
        tally(wb().value(sh, row, col));
      }
    }
  }
  function tally(v: Value) {
    if (v === null) return;
    count++;
    if (typeof v === "number") {
      numCount++;
      sum += v;
      min = Math.min(min, v);
      max = Math.max(max, v);
    }
  }
  return { sum, count, numCount, avg: numCount ? sum / numCount : 0, min, max };
}

// ---------- names, notes, links ----------

export function columnLabel(c: number) {
  return colName(c);
}

export function jumpTo(row: number, col: number) {
  S.sel = { active: { row, col }, ranges: [{ r1: row, c1: col, r2: row, c2: col }] };
  scrollToCell(row, col);
  S.refresh();
}

export function sheetOf(id: string): Sheet | undefined {
  return wb().sheetById(id);
}
