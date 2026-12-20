// Cell addresses: A1 notation, column letters and ranges.

export const MAX_ROWS = 1048576;
export const MAX_COLS = 16384;

export interface CellRef {
  row: number; // 0-based
  col: number; // 0-based
}

export interface Range {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** Key for a cell in a sheet's cell map. */
export function key(row: number, col: number): number {
  return row * MAX_COLS + col;
}

export function unkey(k: number): CellRef {
  return { row: Math.floor(k / MAX_COLS), col: k % MAX_COLS };
}

export function colName(col: number): string {
  let s = "";
  let n = col + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function colIndex(name: string): number {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export function addr(row: number, col: number, absRow = false, absCol = false): string {
  return `${absCol ? "$" : ""}${colName(col)}${absRow ? "$" : ""}${row + 1}`;
}

export function rangeAddr(r: Range): string {
  const n = normRange(r);
  if (n.r1 === n.r2 && n.c1 === n.c2) return addr(n.r1, n.c1);
  if (n.r1 === 0 && n.r2 === MAX_ROWS - 1) return `${colName(n.c1)}:${colName(n.c2)}`;
  if (n.c1 === 0 && n.c2 === MAX_COLS - 1) return `${n.r1 + 1}:${n.r2 + 1}`;
  return `${addr(n.r1, n.c1)}:${addr(n.r2, n.c2)}`;
}

/** Parses "B3" or "$B$3". */
export function parseAddr(text: string): CellRef | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(text.trim());
  if (!m) return null;
  const col = colIndex(m[1]);
  const row = parseInt(m[2], 10) - 1;
  if (row < 0 || row >= MAX_ROWS || col < 0 || col >= MAX_COLS) return null;
  return { row, col };
}

/** Parses "A1", "A1:C4", "A:C" or "2:5" (no sheet name). */
export function parseRange(text: string): Range | null {
  const t = text.trim().replace(/\$/g, "");
  const parts = t.split(":");
  if (parts.length === 1) {
    const a = parseAddr(parts[0]);
    return a ? { r1: a.row, c1: a.col, r2: a.row, c2: a.col } : null;
  }
  if (parts.length !== 2) return null;
  const [p, q] = parts;
  if (/^[A-Za-z]{1,3}$/.test(p) && /^[A-Za-z]{1,3}$/.test(q)) {
    return normRange({ r1: 0, c1: colIndex(p), r2: MAX_ROWS - 1, c2: colIndex(q) });
  }
  if (/^\d+$/.test(p) && /^\d+$/.test(q)) {
    return normRange({ r1: +p - 1, c1: 0, r2: +q - 1, c2: MAX_COLS - 1 });
  }
  const a = parseAddr(p);
  const b = parseAddr(q);
  if (!a || !b) return null;
  return normRange({ r1: a.row, c1: a.col, r2: b.row, c2: b.col });
}

export function normRange(r: Range): Range {
  return { r1: Math.min(r.r1, r.r2), c1: Math.min(r.c1, r.c2), r2: Math.max(r.r1, r.r2), c2: Math.max(r.c1, r.c2) };
}

export function inRange(r: Range, row: number, col: number): boolean {
  return row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2;
}

export function rangesOverlap(a: Range, b: Range): boolean {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

export function rangeSize(r: Range) {
  return { rows: r.r2 - r.r1 + 1, cols: r.c2 - r.c1 + 1 };
}

/** Quotes a sheet name for use in a formula when needed. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}
