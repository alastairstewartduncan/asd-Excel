// Works out which cells a chart draws: its series, their names and their categories.
import { parseRange, quoteSheet, rangeAddr, type Range } from "../engine/address";
import { isDateFormat } from "../engine/format";
import { parseRefText, type Chart, type Sheet, type Workbook } from "../engine/workbook";

export const PALETTE = ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47", "#264478", "#9e480e", "#636363", "#997300"];

export interface CellsRef {
  sheet: Sheet;
  range: Range;
}

export interface SeriesRef {
  /** A fixed name, when it isn't in a cell. */
  name?: string;
  nameRef?: CellsRef;
  cats?: CellsRef;
  vals: CellsRef;
}

export const cellCount = (r: Range) => (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1);

/** "Sheet1!$A$1:$A$5", the way Excel writes references in charts. */
export function absRef(ref: CellsRef): string {
  return `${quoteSheet(ref.sheet.name)}!${rangeAddr(ref.range).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")}`;
}

function find(wb: Workbook, holder: Sheet, text: string | undefined): CellsRef | undefined {
  const r = text ? parseRefText(text) : null;
  const sheet = r && (r.sheet === undefined ? holder : wb.sheetByName(r.sheet));
  return r && sheet ? { sheet, range: { r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2 } } : undefined;
}

export function chartSeries(wb: Workbook, sh: Sheet, c: Chart): SeriesRef[] {
  if (c.series) {
    return c.series.flatMap((s) => {
      const vals = find(wb, sh, s.vals);
      return vals ? [{ name: s.name, nameRef: find(wb, sh, s.nameRef), cats: find(wb, sh, s.cats), vals }] : [];
    });
  }
  const r = parseRange(c.range);
  if (!r) return [];
  const used = wb.used(sh);
  const rr: Range = { r1: r.r1, c1: r.c1, r2: Math.min(r.r2, Math.max(r.r1, used.rows - 1)), c2: Math.min(r.c2, Math.max(r.c1, used.cols - 1)) };
  // "Points" run along each series; "lines" are the series (and the categories).
  const down = c.seriesInColumns;
  const points = down ? rr.r2 - rr.r1 + 1 : rr.c2 - rr.c1 + 1;
  const lines = down ? rr.c2 - rr.c1 + 1 : rr.r2 - rr.r1 + 1;
  const cell = (point: number, line: number) => (down ? { row: rr.r1 + point, col: rr.c1 + line } : { row: rr.r1 + line, col: rr.c1 + point });
  const at = (point: number, line: number) => {
    const p = cell(point, line);
    return wb.value(sh, p.row, p.col);
  };
  const isText = (v: unknown) => typeof v === "string" && v !== "";
  // A heading line when the first point of the value lines is text.
  let heading = lines === 1 && isText(at(0, 0));
  for (let j = 1; j < lines; j++) if (isText(at(0, j))) heading = true;
  const start = heading ? 1 : 0;
  // The first line holds categories when it has text or dates, or a table's top-left corner is left empty.
  let cats = lines > 1 && (c.type === "scatter" || (heading && at(0, 0) === null));
  if (lines > 1 && !cats) {
    for (let i = start; i < points && !cats; i++) cats = isText(at(i, 0));
    const p = cell(Math.min(start, points - 1), 0);
    if (isDateFormat(wb.numFmt(sh, p.row, p.col))) cats = true;
  }
  const strip = (line: number): CellsRef => {
    const a = cell(Math.min(start, points - 1), line), b = cell(points - 1, line);
    return { sheet: sh, range: { r1: a.row, c1: a.col, r2: b.row, c2: b.col } };
  };
  const out: SeriesRef[] = [];
  for (let j = cats ? 1 : 0; j < lines; j++) {
    const top = cell(0, j);
    out.push({
      nameRef: heading ? { sheet: sh, range: { r1: top.row, c1: top.col, r2: top.row, c2: top.col } } : undefined,
      cats: cats ? strip(0) : undefined,
      vals: strip(j),
    });
  }
  return out;
}

/**
 * Turns the exact series of a chart from Excel into one block on the chart's own sheet, when they form one,
 * so the chart can be edited like any other.
 */
export function asBlock(wb: Workbook, sh: Sheet, c: Chart): Chart {
  if (!c.series?.length) return c;
  const refs = chartSeries(wb, sh, c);
  if (refs.length !== c.series.length) return c;
  const all = refs.flatMap((s) => [s.nameRef, s.cats, s.vals]).filter((x) => !!x);
  if (all.some((x) => x.sheet !== sh) || refs.some((s) => s.name !== undefined)) return c;
  const hull = all.map((x) => x.range).reduce((a, b) => ({ r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) }));
  const text = (s: SeriesRef) => [s.nameRef, s.cats, s.vals].map((x) => (x ? rangeAddr(x.range) : "")).join("|");
  const want = refs.map(text).join("/");
  for (const seriesInColumns of [true, false]) {
    const { series: _, ...rest } = c;
    const block: Chart = { ...rest, range: rangeAddr(hull), seriesInColumns };
    if (chartSeries(wb, sh, block).map(text).join("/") === want) return block;
  }
  return c;
}
