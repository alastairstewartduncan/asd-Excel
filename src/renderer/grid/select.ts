// Selection helpers: moving the active cell, extending ranges and jumping to data edges.
import { MAX_COLS, MAX_ROWS, normRange, rangesOverlap, type Range } from "../engine/address";
import { S, curRange } from "../state";

export function clampRow(r: number) {
  return Math.max(0, Math.min(MAX_ROWS - 1, r));
}
export function clampCol(c: number) {
  return Math.max(0, Math.min(MAX_COLS - 1, c));
}

/** Grows a range so it never cuts through a merged cell. */
export function expandForMerges(r: Range): Range {
  let out = normRange(r);
  const merges = S.wb.sheet.merges;
  if (!merges.length) return out;
  let changed = true;
  while (changed) {
    changed = false;
    for (const m of merges) {
      if (rangesOverlap(m, out) && (m.r1 < out.r1 || m.c1 < out.c1 || m.r2 > out.r2 || m.c2 > out.c2)) {
        out = { r1: Math.min(out.r1, m.r1), c1: Math.min(out.c1, m.c1), r2: Math.max(out.r2, m.r2), c2: Math.max(out.c2, m.c2) };
        changed = true;
      }
    }
  }
  return out;
}

export function selectCell(row: number, col: number, add = false) {
  row = clampRow(row);
  col = clampCol(col);
  const m = S.wb.mergeAt(S.wb.sheet, row, col);
  const r = m ? { ...m } : { r1: row, c1: col, r2: row, c2: col };
  S.sel = { active: { row: m ? m.r1 : row, col: m ? m.c1 : col }, ranges: add ? [...S.sel.ranges, r] : [r] };
  S.refresh();
}

export function selectRange(r: Range, active?: { row: number; col: number }) {
  const n = expandForMerges(r);
  S.sel = { active: active ?? { row: n.r1, col: n.c1 }, ranges: [n] };
  S.refresh();
}

/** Extends the current range from the active cell to (row, col). */
export function extendTo(row: number, col: number) {
  const a = S.sel.active;
  const r = expandForMerges({ r1: a.row, c1: a.col, r2: clampRow(row), c2: clampCol(col) });
  S.sel.ranges[S.sel.ranges.length - 1] = r;
  S.refresh();
}

/** The cell at the far corner of the current range (opposite the active cell). */
function farCorner() {
  const r = curRange();
  const a = S.sel.active;
  return { row: a.row === r.r1 ? r.r2 : r.r1, col: a.col === r.c1 ? r.c2 : r.c1 };
}

function hasValue(row: number, col: number) {
  const c = S.wb.getCell(S.wb.sheet, row, col);
  return !!c && (c.v !== undefined || c.f !== undefined);
}

/** Ctrl+Arrow: jump to the edge of the current block of data. */
export function jump(from: { row: number; col: number }, dr: number, dc: number) {
  const used = S.wb.used(S.wb.sheet);
  const maxR = dr > 0 ? Math.max(used.rows, from.row + 1) : MAX_ROWS;
  const maxC = dc > 0 ? Math.max(used.cols, from.col + 1) : MAX_COLS;
  let { row, col } = from;
  const step = () => {
    row += dr;
    col += dc;
  };
  const inside = () => row >= 0 && col >= 0 && row < maxR && col < maxC;
  const cur = hasValue(row, col);
  step();
  if (!inside()) return { row: clampRow(row - dr), col: clampCol(col - dc) };
  if (cur && hasValue(row, col)) {
    while (inside() && hasValue(row, col)) step();
    return { row: clampRow(row - dr), col: clampCol(col - dc) };
  }
  while (inside() && !hasValue(row, col)) step();
  if (!inside()) {
    // No more data: go to the sheet edge (or the end of the data going right/down).
    return { row: dr > 0 ? MAX_ROWS - 1 : dr < 0 ? 0 : row, col: dc > 0 ? MAX_COLS - 1 : dc < 0 ? 0 : col };
  }
  return { row, col };
}

export function move(dr: number, dc: number, opts: { extend?: boolean; jump?: boolean } = {}) {
  const sheet = S.wb.sheet;
  if (opts.extend) {
    const corner = farCorner();
    const target = opts.jump ? jump(corner, dr, dc) : { row: corner.row + dr, col: corner.col + dc };
    extendTo(target.row, target.col);
    return;
  }
  let { row, col } = S.sel.active;
  if (opts.jump) ({ row, col } = jump({ row, col }, dr, dc));
  else {
    // Step out of a merged cell, and skip hidden rows/columns.
    const m = S.wb.mergeAt(sheet, row, col);
    if (m) {
      if (dr > 0) row = m.r2;
      if (dc > 0) col = m.c2;
    }
    do {
      row += dr;
      col += dc;
    } while ((dr && row > 0 && row < MAX_ROWS - 1 && sheet.hiddenRows.has(row)) || (dc && col > 0 && col < MAX_COLS - 1 && sheet.hiddenCols.has(col)));
  }
  selectCell(row, col);
}

/** Enter/Tab inside a multi-cell selection moves within it. */
export function moveWithin(dr: number, dc: number): boolean {
  const r = curRange();
  if (S.sel.ranges.length > 1 || (r.r1 === r.r2 && r.c1 === r.c2)) return false;
  let { row, col } = S.sel.active;
  if (dc) {
    col += dc;
    if (col > r.c2) { col = r.c1; row++; }
    if (col < r.c1) { col = r.c2; row--; }
    if (row > r.r2) row = r.r1;
    if (row < r.r1) row = r.r2;
  } else {
    row += dr;
    if (row > r.r2) { row = r.r1; col++; }
    if (row < r.r1) { row = r.r2; col--; }
    if (col > r.c2) col = r.c1;
    if (col < r.c1) col = r.c2;
  }
  S.sel.active = { row, col };
  S.refresh();
  return true;
}

export function selectAll() {
  // First Ctrl+A selects the current data region, the second the whole sheet.
  const region = currentRegion(S.sel.active.row, S.sel.active.col);
  const r = curRange();
  if (region && !(r.r1 === region.r1 && r.c1 === region.c1 && r.r2 === region.r2 && r.c2 === region.c2)) {
    S.sel = { active: S.sel.active, ranges: [region] };
  } else {
    S.sel = { active: S.sel.active, ranges: [{ r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }] };
  }
  S.refresh();
}

/** The block of data around a cell bounded by empty rows and columns (Ctrl+A, AutoSum, charts, tables). */
export function currentRegion(row: number, col: number): Range | null {
  const filled = (r: number, c: number) => r >= 0 && c >= 0 && hasValue(r, c);
  let r1 = row, r2 = row, c1 = col, c2 = col;
  if (!filled(row, col)) {
    // Look at neighbours.
    const near = [[row - 1, col], [row + 1, col], [row, col - 1], [row, col + 1]].find(([r, c]) => filled(r, c));
    if (!near) return null;
    [r1, c1] = near;
    [r2, c2] = near;
  }
  let grew = true;
  while (grew) {
    grew = false;
    const rowHas = (r: number) => { for (let c = c1 - 1; c <= c2 + 1; c++) if (filled(r, c)) return true; return false; };
    const colHas = (c: number) => { for (let r = r1 - 1; r <= r2 + 1; r++) if (filled(r, c)) return true; return false; };
    if (r1 > 0 && rowHas(r1 - 1)) { r1--; grew = true; }
    if (rowHas(r2 + 1)) { r2++; grew = true; }
    if (c1 > 0 && colHas(c1 - 1)) { c1--; grew = true; }
    if (colHas(c2 + 1)) { c2++; grew = true; }
  }
  return { r1, c1, r2, c2 };
}

export function isWholeCols(r: Range) {
  return r.r1 === 0 && r.r2 === MAX_ROWS - 1;
}
export function isWholeRows(r: Range) {
  return r.c1 === 0 && r.c2 === MAX_COLS - 1;
}
