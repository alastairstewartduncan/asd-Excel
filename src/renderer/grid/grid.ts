// The worksheet grid, drawn on a canvas: headers, cells, gridlines, borders, selection,
// frozen panes, plus mouse handling (select, resize, fill handle, formula pointing).
import { MAX_COLS, MAX_ROWS, addr, colName, inRange, key, normRange, rangesOverlap, type Range } from "../engine/address";
import { formatValue } from "../engine/format";
import { formatGeneralNumber, isErr, type Value } from "../engine/values";
import type { BorderSide, Cell, CellStyle, Sheet, Sparkline, Workbook } from "../engine/workbook";
import { condFor } from "../features/condformat";
import { drawIcon } from "../features/icons";
import { validationAt } from "../features/rules";
import { sparkPoints } from "../features/sparkdata";
import { MOBILE } from "../platform";
import { S, curRange } from "../state";
import { Axis } from "./axis";
import { clampCol, clampRow, expandForMerges, extendTo, selectCell } from "./select";

export const HEADER_H = 22;

export interface View {
  X: Axis;
  Y: Axis;
  hdrW: number;
  hdrH: number;
  fr: number;
  fc: number;
  frozenW: number;
  frozenH: number;
  scrollX: number;
  scrollY: number;
  width: number;
  height: number;
}

export interface Hit {
  area: "corner" | "col" | "row" | "cell";
  row: number;
  col: number;
  /** Near a column's right edge or a row's bottom edge in the headers (for resizing). */
  edge?: number;
  fillHandle?: boolean;
  filterButton?: boolean;
  /** The arrow of the active cell's drop-down list. */
  listButton?: boolean;
}

/** How close (in pixels) a pointer must be to a header edge to resize it; fingers need more room. */
export const hitSlop = { edge: 4 };

/** Hooks other modules plug into. */
export const gridHooks = {
  dblClick: (_row: number, _col: number) => {},
  /** While editing a formula, a click or drag on the grid inserts a reference. Return true to take the event. */
  point: null as null | ((r: Range, phase: "start" | "move" | "end") => boolean),
  contextMenu: (_e: MouseEvent, _hit: Hit) => {},
  fill: (_from: Range, _to: Range) => {},
  resize: (_axis: "col" | "row", _indices: number[], _size: number) => {},
  autofit: (_axis: "col" | "row", _indices: number[]) => {},
  filterMenu: (_col: number, _anchor: { x: number; y: number }) => {},
  /** Opens the active cell's drop-down list. */
  listMenu: () => {},
  afterDraw: (_v: View) => {},
  /** Reference ranges to outline in colour while a formula is being edited. */
  refHighlights: [] as { range: Range; sheet?: string; color: string }[],
};

let host: HTMLElement;
let canvas: HTMLCanvasElement;
let ctx: CanvasRenderingContext2D;
let scroller: HTMLElement;
let spacer: HTMLElement;
let view: View;
let extentRows = 200;
let extentCols = 40;
let drawQueued = false;
let marchOffset = 0;

const dpr = () => window.devicePixelRatio || 1;
const dark = () => document.body.classList.contains("dark");

const COLORS = () =>
  dark()
    ? { bg: "#1e1e1e", grid: "#3a3a3a", text: "#e6e6e6", hdr: "#2b2b2b", hdrText: "#c8c8c8", hdrSel: "#1e4d33", hdrSelText: "#8fe0b0", hdrLine: "#444", sel: "rgba(33,163,102,0.18)", selBorder: "#33c27f", frozen: "#777" }
    : { bg: "#ffffff", grid: "#e1e1e1", text: "#1f1f1f", hdr: "#f5f5f5", hdrText: "#555", hdrSel: "#d3f0e0", hdrSelText: "#0e6b3c", hdrLine: "#d4d4d4", sel: "rgba(33,115,70,0.12)", selBorder: "#107c41", frozen: "#9a9a9a" };

export function createGrid(container: HTMLElement) {
  host = container;
  canvas = document.createElement("canvas");
  canvas.className = "grid-canvas";
  scroller = document.createElement("div");
  scroller.className = "grid-scroll";
  scroller.tabIndex = -1;
  spacer = document.createElement("div");
  spacer.className = "grid-spacer";
  scroller.append(spacer);
  host.append(canvas, scroller);
  ctx = canvas.getContext("2d")!;
  scroller.addEventListener("scroll", () => {
    growExtent();
    redraw();
  });
  new ResizeObserver(() => redraw()).observe(host);
  wireMouse();
  // Marching ants for the copy range.
  setInterval(() => {
    if (S.clip && S.clip.sheetId === S.wb.sheet.id) {
      marchOffset = (marchOffset + 1) % 8;
      redraw();
    }
  }, 120);
  S.redraw = redraw;
}

export function getView(): View {
  return view;
}

export function hostEl() {
  return host;
}

export function scrollerEl() {
  return scroller;
}

function computeView(): View {
  const sh = S.wb.sheet;
  const z = S.zoom;
  const X = new Axis(sh.colWidths, sh.hiddenCols, sh.defaultColWidth, MAX_COLS, z);
  const Y = new Axis(sh.rowHeights, sh.hiddenRows, sh.defaultRowHeight, MAX_ROWS, z);
  const used = S.wb.used(sh);
  const digits = String(Math.max(extentRows, used.rows) + 1).length;
  const hdrW = S.showHeadings ? Math.round(Math.max(34, digits * 7.5 + 14) * Math.max(0.8, z)) : 0;
  const hdrH = S.showHeadings ? Math.round(HEADER_H * Math.max(0.8, z)) : 0;
  const fr = sh.freeze.rows;
  const fc = sh.freeze.cols;
  return {
    X, Y, hdrW, hdrH, fr, fc,
    frozenW: X.pos(fc),
    frozenH: Y.pos(fr),
    scrollX: scroller.scrollLeft,
    scrollY: scroller.scrollTop,
    width: host.clientWidth,
    height: host.clientHeight,
  };
}

/** Makes the scrollable area big enough for the data plus room to grow while scrolling. */
function growExtent() {
  const sh = S.wb.sheet;
  const used = S.wb.used(sh);
  const v = view ?? computeView();
  const visRows = Math.ceil(host.clientHeight / (sh.defaultRowHeight * S.zoom)) + 1;
  const visCols = Math.ceil(host.clientWidth / (sh.defaultColWidth * S.zoom)) + 1;
  const lastRow = v.Y.at(v.scrollY + v.frozenH + host.clientHeight);
  const lastCol = v.X.at(v.scrollX + v.frozenW + host.clientWidth);
  extentRows = Math.min(MAX_ROWS, Math.max(used.rows + 50, S.sel.active.row + visRows, lastRow + visRows, 100));
  extentCols = Math.min(MAX_COLS, Math.max(used.cols + 10, S.sel.active.col + visCols, lastCol + visCols, 26));
}

export function redraw() {
  if (drawQueued) return;
  drawQueued = true;
  requestAnimationFrame(() => {
    drawQueued = false;
    draw();
  });
}

/** Screen x of column c's left edge (relative to the grid host). */
export function colX(v: View, c: number) {
  return v.hdrW + v.X.pos(c) - (c >= v.fc ? v.scrollX : 0);
}
export function rowY(v: View, r: number) {
  return v.hdrH + v.Y.pos(r) - (r >= v.fr ? v.scrollY : 0);
}

/** Rectangle of a cell (or merged area) on screen, relative to the grid host. */
export function cellRect(row: number, col: number): { x: number; y: number; w: number; h: number } {
  const v = view ?? computeView();
  const m = S.wb.mergeAt(S.wb.sheet, row, col);
  const r = m ?? { r1: row, c1: col, r2: row, c2: col };
  const x = colX(v, r.c1);
  const y = rowY(v, r.r1);
  return { x, y, w: v.X.pos(r.c2 + 1) - v.X.pos(r.c1), h: v.Y.pos(r.r2 + 1) - v.Y.pos(r.r1) };
}

function visibleRange(v: View, from: number, axis: Axis, frozenPx: number, scroll: number, size: number, header: number) {
  const a = axis.at(frozenPx + scroll);
  const b = axis.at(frozenPx + scroll + Math.max(0, size - header - frozenPx));
  return [Math.max(from, a), Math.min(axis.max - 1, b)] as const;
}

function draw() {
  if (!host) return;
  growExtent();
  view = computeView();
  const v = view;
  const sh = S.wb.sheet;
  spacer.style.width = `${v.hdrW + v.X.pos(extentCols)}px`;
  spacer.style.height = `${v.hdrH + v.Y.pos(extentRows)}px`;
  // Re-read scroll after resizing the spacer.
  v.scrollX = scroller.scrollLeft;
  v.scrollY = scroller.scrollTop;

  const W = host.clientWidth;
  const H = host.clientHeight;
  const ratio = dpr();
  if (canvas.width !== Math.round(W * ratio) || canvas.height !== Math.round(H * ratio)) {
    canvas.width = Math.round(W * ratio);
    canvas.height = Math.round(H * ratio);
    canvas.style.width = `${W}px`;
    canvas.style.height = `${H}px`;
  }
  ctx.setTransform(ratio, 0, 0, ratio, 0, 0);
  const col = COLORS();
  ctx.fillStyle = col.bg;
  ctx.fillRect(0, 0, W, H);

  const [rs, re] = visibleRange(v, v.fr, v.Y, v.frozenH, v.scrollY, H, v.hdrH);
  const [cs, ce] = visibleRange(v, v.fc, v.X, v.frozenW, v.scrollX, W, v.hdrW);
  const mainClip = { x: v.hdrW + v.frozenW, y: v.hdrH + v.frozenH, w: W, h: H };

  drawRegion(v, sh, rs, re, cs, ce, mainClip);
  if (v.fr) drawRegion(v, sh, 0, v.fr - 1, cs, ce, { x: v.hdrW + v.frozenW, y: v.hdrH, w: W, h: v.frozenH });
  if (v.fc) drawRegion(v, sh, rs, re, 0, v.fc - 1, { x: v.hdrW, y: v.hdrH + v.frozenH, w: v.frozenW, h: H });
  if (v.fr && v.fc) drawRegion(v, sh, 0, v.fr - 1, 0, v.fc - 1, { x: v.hdrW, y: v.hdrH, w: v.frozenW, h: v.frozenH });

  // Freeze lines
  if (v.fr || v.fc) {
    ctx.strokeStyle = col.frozen;
    ctx.lineWidth = 1;
    ctx.beginPath();
    if (v.fr) line(0, v.hdrH + v.frozenH - 0.5, W, v.hdrH + v.frozenH - 0.5);
    if (v.fc) line(v.hdrW + v.frozenW - 0.5, 0, v.hdrW + v.frozenW - 0.5, H);
    ctx.stroke();
  }

  if (S.showHeadings) drawHeaders(v, rs, re, cs, ce);
  gridHooks.afterDraw(v);
}

function line(x1: number, y1: number, x2: number, y2: number) {
  ctx.moveTo(x1, y1);
  ctx.lineTo(x2, y2);
}

const ptToPx = (pt: number) => (pt * 96) / 72;

export function fontFor(s: CellStyle | undefined, zoom = S.zoom): string {
  const size = ptToPx(s?.size ?? S.wb.opts.defaultFontSize) * zoom;
  const fam = s?.font ?? S.wb.opts.defaultFont;
  return `${s?.italic ? "italic " : ""}${s?.bold ? "bold " : ""}${size.toFixed(2)}px "${fam}", "Aptos Narrow", Calibri, "Segoe UI", sans-serif`;
}

interface TextJob {
  text: string;
  x: number;
  y: number;
  w: number;
  h: number;
  /** Area the text may spill into. */
  clipX1: number;
  clipX2: number;
  align: "left" | "center" | "right";
  valign: "top" | "middle" | "bottom";
  style?: CellStyle;
  color: string;
  wrap: boolean;
  indent: number;
}

/** Display text and colour for a value with its style. */
export function displayValue(cell: Cell | undefined, v: Value, width?: number, fmt = cell?.s?.numFmt): { text: string; color?: string; numeric: boolean } {
  if (S.showFormulas && cell?.f !== undefined) return { text: "=" + cell.f, numeric: false };
  const f = formatValue(v, fmt);
  const numeric = typeof v === "number";
  if (numeric && width !== undefined && (!fmt || fmt.toLowerCase() === "general")) {
    // Like Excel, show fewer decimals rather than #### for General numbers.
    ctx.font = fontFor(cell?.s);
    if (ctx.measureText(f.text).width > width - 4) {
      for (let w = 10; w >= 1; w--) {
        const t = formatGeneralNumber(v as number, w);
        if (ctx.measureText(t).width <= width - 4) return { text: t, color: f.color, numeric };
      }
      return { text: "#".repeat(Math.max(1, Math.floor(width / 8))), numeric };
    }
  }
  return { text: f.text, color: f.color, numeric };
}

function drawRegion(v: View, sh: Sheet, r0: number, r1: number, c0: number, c1: number, clip: { x: number; y: number; w: number; h: number }) {
  if (r1 < r0 || c1 < c0) return;
  const colors = COLORS();
  ctx.save();
  ctx.beginPath();
  ctx.rect(clip.x, clip.y, clip.w, clip.h);
  ctx.clip();

  const wb = S.wb;
  const spill = wb.spillMap(sh);
  const sparks = new Map(sh.sparklines.map((s) => [s.cell, s]));
  const xs: number[] = [];
  const ws: number[] = [];
  for (let c = c0; c <= c1 + 1; c++) xs[c - c0] = colX(v, c);
  for (let c = c0; c <= c1; c++) ws[c - c0] = v.X.size(c);
  const ys: number[] = [];
  for (let r = r0; r <= r1 + 1; r++) ys[r - r0] = rowY(v, r);

  const merges = sh.merges.filter((m) => rangesOverlap(m, { r1: r0, c1: c0, r2: r1, c2: c1 }));
  const inMerge = (r: number, c: number) => merges.find((m) => inRange(m, r, c));

  // 1. Backgrounds
  const texts: TextJob[] = [];
  const borders: { x: number; y: number; w: number; h: number; b: NonNullable<CellStyle["border"]> }[] = [];
  const extras: (() => void)[] = [];
  // Columns to the left can overflow text into view.
  const overflowFrom = Math.max(c0 === v.fc ? v.fc : 0, c0 - 12);

  for (let r = r0; r <= r1; r++) {
    const rh = v.Y.size(r);
    if (!rh) continue;
    const y = ys[r - r0];
    for (let c = overflowFrom; c <= c1; c++) {
      const cell = sh.cells.get(key(r, c));
      const visible = c >= c0;
      const x = visible ? xs[c - c0] : colX(v, c);
      const w = visible ? ws[c - c0] : v.X.size(c);
      if (!w) continue;
      const m = merges.length ? inMerge(r, c) : undefined;
      if (m && (m.r1 !== r || m.c1 !== c)) continue; // drawn by the merge's top-left cell
      const spilt = spill?.get(key(r, c));
      const spark = visible && sparks.size ? sparks.get(addr(r, c)) : undefined;
      if (!cell && !spilt && !spark && !sh.cond.length) continue;
      const val = cell || spilt ? wb.value(sh, r, c) : null;
      const cf = sh.cond.length ? condFor(wb, sh, r, c, val) : null;
      if (!cell && !spilt && !spark && !cf) continue;
      const style: CellStyle | undefined = cf?.style ? { ...cell?.s, ...cf.style } : cell?.s;
      const mw = m ? v.X.pos(m.c2 + 1) - v.X.pos(m.c1) : w;
      const mh = m ? v.Y.pos(m.r2 + 1) - v.Y.pos(m.r1) : rh;
      const fill = cf?.scale ?? style?.fill;
      if (visible || m) {
        if (fill) {
          ctx.fillStyle = fill;
          ctx.fillRect(x, y, mw, mh);
        } else if (m) {
          ctx.fillStyle = colors.bg;
          ctx.fillRect(x, y, mw, mh);
        }
        if (cf?.bar) {
          const bw = (mw - 4) * cf.bar.pct;
          const g = ctx.createLinearGradient(x, 0, x + Math.max(1, bw), 0);
          g.addColorStop(0, cf.bar.color);
          g.addColorStop(1, cf.bar.color + "33");
          ctx.fillStyle = g;
          ctx.fillRect(x + 2, y + 2, bw, mh - 4);
        }
        if (spark) extras.push(() => drawSparkline(wb, sh, spark, x, y, mw, mh));
        if (cf?.icon) extras.push(() => drawIcon(ctx, cf.icon!, x + 3 * S.zoom, y + mh / 2 - 6.5 * S.zoom, 13 * S.zoom));
        if (style?.border) borders.push({ x, y, w: mw, h: mh, b: style.border });
        if (cell?.note) extras.push(() => {
          ctx.fillStyle = "#d13438";
          ctx.beginPath();
          ctx.moveTo(x + mw - 6, y);
          ctx.lineTo(x + mw, y);
          ctx.lineTo(x + mw, y + 6);
          ctx.fill();
        });
      }
      if (val === null || val === "") continue;
      const disp = displayValue(cell, val, m ? undefined : w - (cf?.icon ? 16 * S.zoom : 0), spilt ? wb.numFmt(sh, r, c) : undefined);
      if (!disp.text) continue;
      const isNum = disp.numeric && !S.showFormulas;
      const align = style?.align ?? (isNum ? "right" : typeof val === "boolean" || isErr(val) ? "center" : "left");
      const wrap = !!style?.wrap;
      // Text spills into empty neighbours unless it's wrapped, a number or centred in a merge.
      let clipX1 = x;
      let clipX2 = x + mw;
      if (!wrap && !isNum && !m) {
        ctx.font = fontFor(style);
        const tw = ctx.measureText(disp.text).width + 6;
        if (tw > w) {
          if (align !== "right") {
            for (let cc = c + 1; cc < MAX_COLS && clipX2 - x < tw; cc++) {
              if (wb.hasContent(sh, r, cc)) break;
              if (inMerge(r, cc)) break;
              clipX2 += v.X.size(cc);
              if (cc > c1 + 1) break;
            }
          }
          if (align !== "left") {
            for (let cc = c - 1; cc >= 0 && x + w - clipX1 < tw; cc--) {
              if (wb.hasContent(sh, r, cc)) break;
              clipX1 -= v.X.size(cc);
              if (cc < c0 - 1) break;
            }
          }
        }
      }
      if (!visible && clipX2 <= xs[0]) continue;
      texts.push({
        text: disp.text, x, y, w: mw, h: mh, clipX1, clipX2, align,
        valign: style?.valign ?? "bottom",
        style, color: disp.color ?? style?.color ?? colors.text, wrap,
        // Text beside an icon starts after it.
        indent: (style?.indent ?? 0) + (cf?.icon && align === "left" ? 1.8 : 0),
      });
    }
  }

  // 2. Gridlines (under text that overflows)
  if (sh.showGrid) {
    ctx.strokeStyle = colors.grid;
    ctx.lineWidth = 1;
    ctx.beginPath();
    const top = ys[0];
    const bottom = ys[ys.length - 1];
    for (let i = 1; i < xs.length; i++) {
      const xx = Math.round(xs[i]) - 0.5;
      line(xx, top, xx, bottom);
    }
    const left = xs[0];
    const right = xs[xs.length - 1];
    for (let i = 1; i < ys.length; i++) {
      const yy = Math.round(ys[i]) - 0.5;
      line(left, yy, right, yy);
    }
    ctx.stroke();
    // Clear gridlines under overflowing text and inside merges.
    for (const t of texts) {
      if (t.clipX2 - t.clipX1 > t.w || t.clipX1 < t.x) {
        ctx.fillStyle = colors.bg;
        // Only cover parts with no fill of their own.
        ctx.fillRect(Math.max(t.clipX1, t.x + t.w - 1), t.y, t.clipX2 - Math.max(t.clipX1, t.x + t.w - 1) - 1, t.h - 1);
        if (t.clipX1 < t.x) ctx.fillRect(t.clipX1, t.y, t.x - t.clipX1 + 1, t.h - 1);
      }
    }
    for (const m of merges) {
      const x = colX(v, m.c1);
      const y = rowY(v, m.r1);
      const c = sh.cells.get(key(m.r1, m.c1));
      ctx.fillStyle = c?.s?.fill ?? colors.bg;
      ctx.fillRect(x, y, v.X.pos(m.c2 + 1) - v.X.pos(m.c1) - 1, v.Y.pos(m.r2 + 1) - v.Y.pos(m.r1) - 1);
    }
  }

  // 3. Text
  for (const t of texts) drawText(t);
  // 4. Borders
  for (const b of borders) drawBorders(b.x, b.y, b.w, b.h, b.b);
  for (const e of extras) e();

  // 5. Filter buttons
  if (sh.filter) {
    const f = sh.filter.range;
    const r = f.r1;
    if (r >= r0 && r <= r1) {
      for (let c = Math.max(c0, f.c1); c <= Math.min(c1, f.c2); c++) {
        const x = xs[c - c0] + ws[c - c0] - 17;
        const y = ys[r - r0] + v.Y.size(r) - 17;
        const active = !!sh.filter.hidden[c]?.length || sh.filter.sort?.col === c;
        ctx.fillStyle = dark() ? "#333" : "#fff";
        ctx.strokeStyle = active ? colors.selBorder : "#9a9a9a";
        ctx.fillRect(x, y, 15, 15);
        ctx.strokeRect(x + 0.5, y + 0.5, 14, 14);
        ctx.fillStyle = active ? colors.selBorder : "#555";
        ctx.beginPath();
        if (sh.filter.hidden[c]?.length) {
          // funnel
          ctx.moveTo(x + 3, y + 4); ctx.lineTo(x + 12, y + 4); ctx.lineTo(x + 8.5, y + 8); ctx.lineTo(x + 8.5, y + 12); ctx.lineTo(x + 6.5, y + 12); ctx.lineTo(x + 6.5, y + 8);
        } else {
          ctx.moveTo(x + 4, y + 6); ctx.lineTo(x + 11, y + 6); ctx.lineTo(x + 7.5, y + 10);
        }
        ctx.fill();
      }
    }
  }

  // 6. Selection, copy marquee, formula references
  drawSelection(v, colors);
  ctx.restore();
}

function rectOf(v: View, r: Range) {
  const n = normRange(r);
  const x1 = colX(v, n.c1);
  const y1 = rowY(v, n.r1);
  const x2 = colX(v, Math.min(MAX_COLS, n.c2 + 1));
  const y2 = rowY(v, Math.min(MAX_ROWS, n.r2 + 1));
  // Ranges across the freeze line: the scrolled end may sit left/above the frozen part.
  return { x: x1, y: y1, w: Math.max(0, x2 - x1), h: Math.max(0, y2 - y1) };
}

function drawSelection(v: View, colors: ReturnType<typeof COLORS>) {
  const sel = S.sel;
  // Outline the results that spill from (or into) the active cell.
  const spill = S.wb.spillAt(sh(), sel.active.row, sel.active.col);
  if (spill) {
    const sr = rectOf(v, clampToExtent(spill.area));
    ctx.strokeStyle = "#2f7fd8";
    ctx.lineWidth = 1;
    ctx.strokeRect(sr.x - 0.5, sr.y - 0.5, sr.w, sr.h);
  }
  // Shade the selection, leaving the active cell clear (even-odd fill).
  const a = cellRect(sel.active.row, sel.active.col);
  ctx.fillStyle = colors.sel;
  sel.ranges.forEach((r, i) => {
    const rr = rectOf(v, clampToExtent(r));
    ctx.beginPath();
    ctx.rect(rr.x, rr.y, rr.w, rr.h);
    if (i === sel.ranges.length - 1) ctx.rect(a.x, a.y, a.w, a.h);
    ctx.fill("evenodd");
  });
  const cur = clampToExtent(curRange());
  const rr = rectOf(v, cur);
  ctx.strokeStyle = colors.selBorder;
  ctx.lineWidth = 2;
  ctx.strokeRect(rr.x + 0.5, rr.y + 0.5, rr.w - 1, rr.h - 1);
  if (!isSingle(cur)) {
    ctx.lineWidth = 1;
    ctx.strokeRect(a.x + 1.5, a.y + 1.5, a.w - 3, a.h - 3);
  }
  // Fill handle
  if (sel.ranges.length === 1) {
    ctx.fillStyle = colors.selBorder;
    ctx.fillRect(rr.x + rr.w - 4, rr.y + rr.h - 4, 7, 7);
    ctx.fillStyle = colors.bg;
    ctx.fillRect(rr.x + rr.w - 5, rr.y + rr.h - 5, 1, 9);
    ctx.fillRect(rr.x + rr.w - 5, rr.y + rr.h - 5, 9, 1);
  }
  // Fill drag preview
  if (fillPreview) {
    const fp = rectOf(v, fillPreview);
    ctx.setLineDash([3, 3]);
    ctx.strokeStyle = "#666";
    ctx.lineWidth = 1;
    ctx.strokeRect(fp.x + 0.5, fp.y + 0.5, fp.w - 1, fp.h - 1);
    ctx.setLineDash([]);
  }
  // Arrow for a drop-down list
  const dd = listButtonRect();
  if (dd) {
    ctx.fillStyle = dark() ? "#3a3a3a" : "#f3f3f3";
    ctx.strokeStyle = "#9a9a9a";
    ctx.lineWidth = 1;
    ctx.fillRect(dd.x, dd.y, dd.w, dd.h);
    ctx.strokeRect(dd.x + 0.5, dd.y + 0.5, dd.w - 1, dd.h - 1);
    ctx.fillStyle = dark() ? "#ddd" : "#444";
    const mx = dd.x + dd.w / 2, my = dd.y + dd.h / 2;
    ctx.beginPath();
    ctx.moveTo(mx - 4, my - 2);
    ctx.lineTo(mx + 4, my - 2);
    ctx.lineTo(mx, my + 3);
    ctx.fill();
  }
  if (S.clip && S.clip.sheetId === sh().id) {
    const cr = rectOf(v, S.clip.range);
    ctx.setLineDash([4, 4]);
    ctx.lineDashOffset = -marchOffset;
    ctx.strokeStyle = colors.selBorder;
    ctx.lineWidth = 2;
    ctx.strokeRect(cr.x + 1, cr.y + 1, cr.w - 2, cr.h - 2);
    ctx.setLineDash([]);
  }
  for (const h of gridHooks.refHighlights) {
    if (h.sheet && h.sheet.toLowerCase() !== sh().name.toLowerCase()) continue;
    const hr = rectOf(v, clampToExtent(h.range));
    ctx.strokeStyle = h.color;
    ctx.lineWidth = 2;
    ctx.strokeRect(hr.x + 1, hr.y + 1, hr.w - 2, hr.h - 2);
    ctx.fillStyle = h.color + "22";
    ctx.fillRect(hr.x + 1, hr.y + 1, hr.w - 2, hr.h - 2);
  }
}

/** Where the drop-down arrow is, when the active cell has a list to pick from. It sits just outside the cell. */
export function listButtonRect(): { x: number; y: number; w: number; h: number } | null {
  const { row, col } = S.sel.active;
  const rule = validationAt(sh(), row, col);
  if (rule?.type !== "list" || !view) return null;
  const c = cellRect(row, col);
  // Fingers need a bigger button, clear of the round selection handle.
  const size = MOBILE ? 28 : Math.max(16, Math.min(20, c.h));
  const gap = MOBILE ? 16 : 0;
  // At the right edge of the window there's only room inside the cell.
  const x = c.x + c.w + gap + size > host.clientWidth ? c.x + c.w - gap - size : c.x + c.w + gap;
  return { x, y: c.y + c.h - size, w: size, h: size };
}

const sh = () => S.wb.sheet;
const isSingle = (r: Range) => {
  if (r.r1 === r.r2 && r.c1 === r.c2) return true;
  const m = S.wb.mergeAt(sh(), r.r1, r.c1);
  return !!m && m.r1 === r.r1 && m.c1 === r.c1 && m.r2 === r.r2 && m.c2 === r.c2;
};

function clampToExtent(r: Range): Range {
  return { r1: r.r1, c1: r.c1, r2: Math.min(r.r2, extentRows + 200), c2: Math.min(r.c2, extentCols + 50) };
}

function drawText(t: TextJob) {
  ctx.save();
  ctx.beginPath();
  ctx.rect(t.clipX1 + 1, t.y, t.clipX2 - t.clipX1 - 2, t.h);
  ctx.clip();
  ctx.font = fontFor(t.style);
  ctx.fillStyle = t.color;
  ctx.textBaseline = "alphabetic";
  const size = ptToPx(t.style?.size ?? S.wb.opts.defaultFontSize) * S.zoom;
  const pad = 3 * S.zoom + t.indent * 9 * S.zoom;
  const lineH = size * 1.25;
  let lines = t.wrap ? wrapLines(t.text, t.w - 2 * pad) : t.text.split("\n").slice(0, 1);
  if (!t.wrap && t.text.includes("\n")) lines = [t.text.replace(/\n/g, " ")];
  const totalH = lines.length * lineH;
  let y0: number;
  if (t.valign === "top") y0 = t.y + 2 + size;
  else if (t.valign === "middle") y0 = t.y + (t.h - totalH) / 2 + size;
  else y0 = t.y + t.h - totalH - 3 * S.zoom + size;
  for (let i = 0; i < lines.length; i++) {
    const s = lines[i];
    const w = ctx.measureText(s).width;
    let x: number;
    if (t.align === "right") x = t.x + t.w - pad - w;
    else if (t.align === "center") x = t.x + (t.w - w) / 2;
    else x = t.x + pad;
    const y = y0 + i * lineH;
    ctx.fillText(s, x, y);
    if (t.style?.underline || t.style?.strike) {
      ctx.fillRect(x, t.style.underline ? y + 1.5 : y - size * 0.3, w, Math.max(1, size / 14));
    }
  }
  ctx.restore();
}

export function wrapLines(text: string, width: number): string[] {
  const out: string[] = [];
  for (const para of text.split("\n")) {
    const words = para.split(/(\s+)/);
    let cur = "";
    for (const w of words) {
      const next = cur + w;
      if (cur && ctx.measureText(next.trimEnd()).width > width) {
        out.push(cur.trimEnd());
        cur = w.trimStart();
        // Break very long words.
        while (ctx.measureText(cur).width > width && cur.length > 1) {
          let k = cur.length - 1;
          while (k > 1 && ctx.measureText(cur.slice(0, k)).width > width) k--;
          out.push(cur.slice(0, k));
          cur = cur.slice(k);
        }
      } else cur = next;
    }
    out.push(cur.trimEnd());
  }
  return out;
}

/** Height in points needed to show a cell's wrapped text (for auto-fitting rows). */
export function measureCellHeight(cell: Cell, value: Value, widthPx: number): number {
  ctx.font = fontFor(cell.s, 1);
  const size = ptToPx(cell.s?.size ?? S.wb.opts.defaultFontSize);
  const text = displayValue(cell, value).text;
  const lines = cell.s?.wrap ? wrapLines(text, widthPx - 6).length : 1;
  return Math.ceil(lines * size * 1.25 + 6);
}

/** Width in pixels needed to show a cell's text (for auto-fitting columns). */
export function measureCellWidth(cell: Cell, value: Value): number {
  ctx.font = fontFor(cell.s, 1);
  const text = displayValue(cell, value).text;
  return Math.ceil(Math.max(...text.split("\n").map((l) => ctx.measureText(l).width)) + 10 + (cell.s?.indent ?? 0) * 9);
}

function drawSparkline(wb: Workbook, sheet: Sheet, s: Sparkline, x: number, y: number, w: number, hgt: number) {
  const marks = sparkPoints(wb, sheet, s, w - 8, hgt - 6);
  ctx.save();
  ctx.translate(x + 4, y + 3);
  ctx.fillStyle = s.color;
  ctx.strokeStyle = s.color;
  if (marks.line.length) {
    ctx.lineWidth = Math.max(1, 1.4 * S.zoom);
    ctx.lineJoin = "round";
    ctx.beginPath();
    marks.line.forEach((p) => (p.move ? ctx.moveTo(p.x, p.y) : ctx.lineTo(p.x, p.y)));
    ctx.stroke();
    const end = marks.line[marks.line.length - 1];
    ctx.beginPath();
    ctx.arc(end.x, end.y, 2 * S.zoom, 0, Math.PI * 2);
    ctx.fill();
  }
  for (const b of marks.bars) {
    ctx.fillStyle = b.negative ? "#d13438" : s.color;
    ctx.fillRect(b.x, b.y, b.w, b.h);
  }
  ctx.restore();
}

function drawBorders(x: number, y: number, w: number, h: number, b: NonNullable<CellStyle["border"]>) {
  const side = (s: BorderSide | undefined, x1: number, y1: number, x2: number, y2: number) => {
    if (!s) return;
    ctx.strokeStyle = s.color ?? (dark() ? "#ddd" : "#000");
    ctx.lineWidth = s.style === "thick" ? 3 : s.style === "medium" ? 2 : 1;
    ctx.setLineDash(s.style === "dashed" ? [4, 2] : s.style === "dotted" ? [1, 2] : []);
    ctx.beginPath();
    if (s.style === "double") {
      const dx = y1 === y2 ? 0 : 1.5;
      const dy = y1 === y2 ? 1.5 : 0;
      line(x1 - dx, y1 - dy, x2 - dx, y2 - dy);
      line(x1 + dx, y1 + dy, x2 + dx, y2 + dy);
    } else line(x1, y1, x2, y2);
    ctx.stroke();
    ctx.setLineDash([]);
  };
  const L = Math.round(x) - 0.5, T = Math.round(y) - 0.5, R = Math.round(x + w) - 0.5, B = Math.round(y + h) - 0.5;
  side(b.top, L, T, R, T);
  side(b.bottom, L, B, R, B);
  side(b.left, L, T, L, B);
  side(b.right, R, T, R, B);
}

function drawHeaders(v: View, rs: number, re: number, cs: number, ce: number) {
  const colors = COLORS();
  const W = host.clientWidth;
  const H = host.clientHeight;
  const z = Math.max(0.8, S.zoom);
  ctx.font = `${(11 * z).toFixed(1)}px "Segoe UI", sans-serif`;
  ctx.textBaseline = "middle";
  ctx.textAlign = "center";
  const sel = S.sel.ranges.map(normRange);
  const colSel = (c: number) => sel.some((r) => c >= r.c1 && c <= r.c2);
  const rowSel = (r: number) => sel.some((x) => r >= x.r1 && r <= x.r2);
  const colFull = (c: number) => sel.some((r) => c >= r.c1 && c <= r.c2 && r.r1 === 0 && r.r2 === MAX_ROWS - 1);
  const rowFull = (r: number) => sel.some((x) => r >= x.r1 && r <= x.r2 && x.c1 === 0 && x.c2 === MAX_COLS - 1);

  const drawCols = (c0: number, c1: number, clipX: number, clipW: number) => {
    ctx.save();
    ctx.beginPath();
    ctx.rect(clipX, 0, clipW, v.hdrH);
    ctx.clip();
    ctx.fillStyle = colors.hdr;
    ctx.fillRect(clipX, 0, clipW, v.hdrH);
    for (let c = c0; c <= c1; c++) {
      const w = v.X.size(c);
      if (!w) continue;
      const x = colX(v, c);
      if (colSel(c)) {
        ctx.fillStyle = colFull(c) ? colors.selBorder : colors.hdrSel;
        ctx.fillRect(x, 0, w, v.hdrH);
        ctx.fillStyle = colors.selBorder;
        ctx.fillRect(x, v.hdrH - 2, w, 2);
      }
      ctx.fillStyle = colFull(c) ? "#fff" : colSel(c) ? colors.hdrSelText : colors.hdrText;
      ctx.fillText(colName(c), x + w / 2, v.hdrH / 2 + 1);
      ctx.fillStyle = colors.hdrLine;
      ctx.fillRect(Math.round(x + w) - 1, 0, 1, v.hdrH);
    }
    ctx.restore();
  };
  const drawRows = (r0: number, r1: number, clipY: number, clipH: number) => {
    ctx.save();
    ctx.beginPath();
    ctx.rect(0, clipY, v.hdrW, clipH);
    ctx.clip();
    ctx.fillStyle = colors.hdr;
    ctx.fillRect(0, clipY, v.hdrW, clipH);
    for (let r = r0; r <= r1; r++) {
      const h = v.Y.size(r);
      if (!h) continue;
      const y = rowY(v, r);
      if (rowSel(r)) {
        ctx.fillStyle = rowFull(r) ? colors.selBorder : colors.hdrSel;
        ctx.fillRect(0, y, v.hdrW, h);
        ctx.fillStyle = colors.selBorder;
        ctx.fillRect(v.hdrW - 2, y, 2, h);
      }
      ctx.fillStyle = rowFull(r) ? "#fff" : rowSel(r) ? colors.hdrSelText : colors.hdrText;
      ctx.fillText(String(r + 1), v.hdrW / 2, y + h / 2 + 1);
      ctx.fillStyle = colors.hdrLine;
      ctx.fillRect(0, Math.round(y + h) - 1, v.hdrW, 1);
    }
    ctx.restore();
  };
  drawCols(cs, ce, v.hdrW + v.frozenW, W);
  if (v.fc) drawCols(0, v.fc - 1, v.hdrW, v.frozenW);
  drawRows(rs, re, v.hdrH + v.frozenH, H);
  if (v.fr) drawRows(0, v.fr - 1, v.hdrH, v.frozenH);
  // Corner with the select-all triangle
  ctx.fillStyle = colors.hdr;
  ctx.fillRect(0, 0, v.hdrW, v.hdrH);
  ctx.fillStyle = "#b5b5b5";
  ctx.beginPath();
  ctx.moveTo(v.hdrW - 4, v.hdrH - 4);
  ctx.lineTo(v.hdrW - 4, v.hdrH - 14);
  ctx.lineTo(v.hdrW - 14, v.hdrH - 4);
  ctx.fill();
  ctx.fillStyle = colors.hdrLine;
  ctx.fillRect(0, v.hdrH - 1, W, 1);
  ctx.fillRect(v.hdrW - 1, 0, 1, H);
  ctx.textAlign = "start";
  ctx.textBaseline = "alphabetic";
}

// ---------- scrolling ----------

/** Scrolls so a cell is fully visible. */
export function scrollToCell(row: number, col: number) {
  const v = view ?? computeView();
  if (row >= v.fr) {
    const top = v.Y.pos(row) - v.frozenH;
    const bottom = v.Y.pos(row + 1) - v.frozenH;
    const viewH = host.clientHeight - v.hdrH - v.frozenH;
    if (top < scroller.scrollTop) scroller.scrollTop = top;
    else if (bottom > scroller.scrollTop + viewH) {
      extentRows = Math.max(extentRows, row + 50);
      spacer.style.height = `${v.hdrH + v.Y.pos(extentRows)}px`;
      scroller.scrollTop = bottom - viewH;
    }
  }
  if (col >= v.fc) {
    const left = v.X.pos(col) - v.frozenW;
    const right = v.X.pos(col + 1) - v.frozenW;
    const viewW = host.clientWidth - v.hdrW - v.frozenW;
    if (left < scroller.scrollLeft) scroller.scrollLeft = left;
    else if (right > scroller.scrollLeft + viewW) {
      extentCols = Math.max(extentCols, col + 10);
      spacer.style.width = `${v.hdrW + v.X.pos(extentCols)}px`;
      scroller.scrollLeft = Math.min(right - viewW, right - v.X.size(col));
    }
  }
  redraw();
}

export function scrollToTop() {
  scroller.scrollTop = 0;
  scroller.scrollLeft = 0;
  redraw();
}

/** Scrolls by a number of pages (Page Up/Down). Returns the row now at the top. */
export function pageRows(dir: 1 | -1): number {
  const v = view ?? computeView();
  const rows = Math.max(1, Math.floor((host.clientHeight - v.hdrH - v.frozenH) / (S.wb.sheet.defaultRowHeight * S.zoom)) - 1);
  return rows * dir;
}

// ---------- hit testing ----------

export function hitTest(clientX: number, clientY: number): Hit {
  const v = view ?? computeView();
  const rect = host.getBoundingClientRect();
  const x = clientX - rect.left;
  const y = clientY - rect.top;
  const colAt = (px: number) => (px - v.hdrW < v.frozenW ? v.X.at(px - v.hdrW) : v.X.at(px - v.hdrW + v.scrollX));
  const rowAt = (py: number) => (py - v.hdrH < v.frozenH ? v.Y.at(py - v.hdrH) : v.Y.at(py - v.hdrH + v.scrollY));
  const col = clampCol(colAt(Math.max(v.hdrW, x)));
  const row = clampRow(rowAt(Math.max(v.hdrH, y)));
  if (x < v.hdrW && y < v.hdrH) return { area: "corner", row: 0, col: 0 };
  if (y < v.hdrH) {
    const right = colX(v, col) + v.X.size(col);
    const left = colX(v, col);
    let edge: number | undefined;
    if (Math.abs(x - right) <= hitSlop.edge) edge = col;
    else if (Math.abs(x - left) <= hitSlop.edge - 1 && col > 0) edge = prevVisible(v.X, col);
    return { area: "col", row, col, edge };
  }
  if (x < v.hdrW) {
    const bottom = rowY(v, row) + v.Y.size(row);
    const top = rowY(v, row);
    let edge: number | undefined;
    if (Math.abs(y - bottom) <= hitSlop.edge - 1) edge = row;
    else if (Math.abs(y - top) <= hitSlop.edge - 2 && row > 0) edge = prevVisible(v.Y, row);
    return { area: "row", row, col, edge };
  }
  const cr = clampToExtent(curRange());
  const rr = rectOf(v, cr);
  const fillHandle = S.sel.ranges.length === 1 && Math.abs(x - (rr.x + rr.w)) <= 5 && Math.abs(y - (rr.y + rr.h)) <= 5;
  let filterButton = false;
  const f = S.wb.sheet.filter;
  if (f && row === f.range.r1 && col >= f.range.c1 && col <= f.range.c2) {
    const bx = colX(v, col) + v.X.size(col) - 17;
    const by = rowY(v, row) + v.Y.size(row) - 17;
    filterButton = x >= bx && x <= bx + 15 && y >= by && y <= by + 15;
  }
  const dd = listButtonRect();
  const listButton = !!dd && x >= dd.x && x <= dd.x + dd.w && y >= dd.y && y <= dd.y + dd.h;
  return { area: "cell", row, col, fillHandle: fillHandle && !listButton, filterButton, listButton };
}

function prevVisible(axis: Axis, i: number) {
  let j = i - 1;
  while (j > 0 && axis.size(j) === 0) j--;
  return j;
}

// ---------- mouse ----------

let fillPreview: Range | null = null;

function wireMouse() {
  let drag: null | {
    mode: "cells" | "cols" | "rows" | "resizeCol" | "resizeRow" | "fill" | "point";
    start: { row: number; col: number };
    index?: number;
    origin?: number;
    startSize?: number;
    lastX: number;
    lastY: number;
  } = null;
  let autoScroll: number | undefined;

  const onMove = (e: MouseEvent) => {
    if (!drag) return;
    drag.lastX = e.clientX;
    drag.lastY = e.clientY;
    handleDrag(e.clientX, e.clientY);
  };

  const handleDrag = (cx: number, cy: number) => {
    if (!drag) return;
    const hit = hitTest(cx, cy);
    switch (drag.mode) {
      case "cells":
        extendTo(hit.row, hit.col);
        break;
      case "cols":
        S.sel.ranges[S.sel.ranges.length - 1] = { r1: 0, c1: Math.min(drag.start.col, hit.col), r2: MAX_ROWS - 1, c2: Math.max(drag.start.col, hit.col) };
        S.refresh();
        break;
      case "rows":
        S.sel.ranges[S.sel.ranges.length - 1] = { r1: Math.min(drag.start.row, hit.row), c1: 0, r2: Math.max(drag.start.row, hit.row), c2: MAX_COLS - 1 };
        S.refresh();
        break;
      case "resizeCol":
      case "resizeRow": {
        const isCol = drag.mode === "resizeCol";
        const delta = ((isCol ? cx : cy) - drag.origin!) / S.zoom;
        const size = Math.max(0, Math.round(drag.startSize! + delta));
        showResizeTip(cx, cy, isCol ? `Width: ${size} pixels` : `Height: ${Math.round(size * 0.75 * 100) / 100} (${size} pixels)`);
        resizeGuide = { axis: isCol ? "col" : "row", index: drag.index!, size };
        // Live preview
        const map = isCol ? S.wb.sheet.colWidths : S.wb.sheet.rowHeights;
        map.set(drag.index!, size);
        redraw();
        break;
      }
      case "fill": {
        const r = curRange();
        const dr = hit.row > r.r2 ? hit.row - r.r2 : hit.row < r.r1 ? hit.row - r.r1 : 0;
        const dc = hit.col > r.c2 ? hit.col - r.c2 : hit.col < r.c1 ? hit.col - r.c1 : 0;
        if (!dr && !dc) fillPreview = null;
        else if (Math.abs(dr) >= Math.abs(dc)) fillPreview = dr > 0 ? { ...r, r2: hit.row } : { ...r, r1: hit.row };
        else fillPreview = dc > 0 ? { ...r, c2: hit.col } : { ...r, c1: hit.col };
        redraw();
        break;
      }
      case "point":
        gridHooks.point?.({ r1: drag.start.row, c1: drag.start.col, r2: hit.row, c2: hit.col }, "move");
        break;
    }
  };

  const stopAuto = () => {
    clearInterval(autoScroll);
    autoScroll = undefined;
  };

  scroller.addEventListener("mousedown", (e) => {
    if (e.button === 1) return;
    const hit = hitTest(e.clientX, e.clientY);
    if (e.button === 2) {
      // Right-click inside the selection keeps it; elsewhere selects the cell/row/column.
      const inside = S.sel.ranges.some((r) => inRange(normRange(r), hit.row, hit.col));
      if (!inside) {
        if (hit.area === "cell") selectCell(hit.row, hit.col);
        else if (hit.area === "col") {
          S.sel = { active: { row: 0, col: hit.col }, ranges: [{ r1: 0, c1: hit.col, r2: MAX_ROWS - 1, c2: hit.col }] };
          S.refresh();
        } else if (hit.area === "row") {
          S.sel = { active: { row: hit.row, col: 0 }, ranges: [{ r1: hit.row, c1: 0, r2: hit.row, c2: MAX_COLS - 1 }] };
          S.refresh();
        }
      }
      return;
    }
    e.preventDefault();
    focusGrid();
    if (gridHooks.point && hit.area === "cell" && gridHooks.point({ r1: hit.row, c1: hit.col, r2: hit.row, c2: hit.col }, "start")) {
      drag = { mode: "point", start: { row: hit.row, col: hit.col }, lastX: e.clientX, lastY: e.clientY };
    } else if (hit.area === "corner") {
      S.sel = { active: { row: 0, col: 0 }, ranges: [{ r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }] };
      S.refresh();
      return;
    } else if (hit.area === "col") {
      if (hit.edge !== undefined) {
        if (e.detail === 2) {
          gridHooks.autofit("col", selectedIndices("col", hit.edge));
          return;
        }
        drag = { mode: "resizeCol", start: hit, index: hit.edge, origin: e.clientX, startSize: view.X.size(hit.edge) / S.zoom, lastX: e.clientX, lastY: e.clientY };
      } else {
        const range = { r1: 0, c1: hit.col, r2: MAX_ROWS - 1, c2: hit.col };
        if (e.shiftKey) {
          const a = S.sel.active.col;
          S.sel.ranges[S.sel.ranges.length - 1] = { r1: 0, c1: Math.min(a, hit.col), r2: MAX_ROWS - 1, c2: Math.max(a, hit.col) };
        } else S.sel = { active: { row: Math.max(view.fr ? 0 : view.Y.at(view.scrollY), 0), col: hit.col }, ranges: e.ctrlKey ? [...S.sel.ranges, range] : [range] };
        S.sel.active = { row: 0, col: hit.col };
        S.refresh();
        drag = { mode: "cols", start: { row: 0, col: e.shiftKey ? S.sel.active.col : hit.col }, lastX: e.clientX, lastY: e.clientY };
      }
    } else if (hit.area === "row") {
      if (hit.edge !== undefined) {
        if (e.detail === 2) {
          gridHooks.autofit("row", selectedIndices("row", hit.edge));
          return;
        }
        drag = { mode: "resizeRow", start: hit, index: hit.edge, origin: e.clientY, startSize: view.Y.size(hit.edge) / S.zoom, lastX: e.clientX, lastY: e.clientY };
      } else {
        const range = { r1: hit.row, c1: 0, r2: hit.row, c2: MAX_COLS - 1 };
        if (e.shiftKey) {
          const a = S.sel.active.row;
          S.sel.ranges[S.sel.ranges.length - 1] = { r1: Math.min(a, hit.row), c1: 0, r2: Math.max(a, hit.row), c2: MAX_COLS - 1 };
        } else S.sel = { active: { row: hit.row, col: 0 }, ranges: e.ctrlKey ? [...S.sel.ranges, range] : [range] };
        S.refresh();
        drag = { mode: "rows", start: { row: e.shiftKey ? S.sel.active.row : hit.row, col: 0 }, lastX: e.clientX, lastY: e.clientY };
      }
    } else {
      if (hit.listButton) {
        gridHooks.listMenu();
        return;
      }
      if (hit.filterButton) {
        const v = view;
        gridHooks.filterMenu(hit.col, { x: host.getBoundingClientRect().left + colX(v, hit.col) + v.X.size(hit.col) - 17, y: host.getBoundingClientRect().top + rowY(v, hit.row) + v.Y.size(hit.row) });
        return;
      }
      if (hit.fillHandle) {
        drag = { mode: "fill", start: hit, lastX: e.clientX, lastY: e.clientY };
        if (e.detail === 2) {
          drag = null;
          fillDown();
        }
        return;
      }
      if (e.detail === 2) {
        gridHooks.dblClick(hit.row, hit.col);
        return;
      }
      if (e.shiftKey) extendTo(hit.row, hit.col);
      else selectCell(hit.row, hit.col, e.ctrlKey);
      drag = { mode: "cells", start: hit, lastX: e.clientX, lastY: e.clientY };
    }
    window.addEventListener("mousemove", onMove);
    autoScroll = window.setInterval(() => {
      if (!drag || !["cells", "cols", "rows", "fill", "point"].includes(drag.mode)) return;
      const r = host.getBoundingClientRect();
      const v = view;
      let dx = 0, dy = 0;
      if (drag.lastX > r.right - 4) dx = 30;
      else if (drag.lastX < r.left + v.hdrW + v.frozenW && v.scrollX > 0 && drag.mode !== "rows") dx = -30;
      if (drag.lastY > r.bottom - 4) dy = 30;
      else if (drag.lastY < r.top + v.hdrH + v.frozenH && v.scrollY > 0 && drag.mode !== "cols") dy = -30;
      if (dx || dy) {
        scroller.scrollLeft += dx;
        scroller.scrollTop += dy;
        view = computeView();
        handleDrag(Math.min(Math.max(drag.lastX, r.left + v.hdrW + 1), r.right - 2), Math.min(Math.max(drag.lastY, r.top + v.hdrH + 1), r.bottom - 2));
      }
    }, 50);
    window.addEventListener("mouseup", function up() {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", up);
      stopAuto();
      const d = drag;
      drag = null;
      if (!d) return;
      if (d.mode === "resizeCol" || d.mode === "resizeRow") {
        hideResizeTip();
        const g = resizeGuide;
        resizeGuide = null;
        if (g) {
          const isCol = g.axis === "col";
          // Restore, then apply as an undoable change to every selected column/row.
          const map = isCol ? S.wb.sheet.colWidths : S.wb.sheet.rowHeights;
          map.delete(g.index);
          gridHooks.resize(g.axis, selectedIndices(g.axis, g.index), g.size);
        }
      } else if (d.mode === "fill") {
        const to = fillPreview;
        fillPreview = null;
        if (to) gridHooks.fill(curRange(), to);
        redraw();
      } else if (d.mode === "point") {
        gridHooks.point?.({ r1: d.start.row, c1: d.start.col, r2: d.start.row, c2: d.start.col }, "end");
      }
    });
  });

  scroller.addEventListener("mousemove", (e) => {
    if (drag) return;
    const hit = hitTest(e.clientX, e.clientY);
    let cursor = "cell";
    if (hit.area === "col") cursor = hit.edge !== undefined ? "col-resize" : "s-resize";
    else if (hit.area === "row") cursor = hit.edge !== undefined ? "row-resize" : "e-resize";
    else if (hit.area === "corner") cursor = "default";
    else if (hit.fillHandle) cursor = "crosshair";
    else if (hit.filterButton || hit.listButton) cursor = "pointer";
    scroller.style.cursor = cursor;
    showNoteTip(hit, e);
  });
  scroller.addEventListener("mouseleave", () => hideNoteTip());

  scroller.addEventListener("contextmenu", (e) => {
    e.preventDefault();
    gridHooks.contextMenu(e, hitTest(e.clientX, e.clientY));
  });

  scroller.addEventListener("wheel", (e) => {
    if (e.ctrlKey) {
      e.preventDefault();
      import("../commands").then((m) => m.setZoom(S.zoom + (e.deltaY < 0 ? 0.1 : -0.1)));
    }
  }, { passive: false });
}

let resizeGuide: null | { axis: "col" | "row"; index: number; size: number } = null;

/** Columns or rows to resize: every selected whole column/row if the edge belongs to one. */
function selectedIndices(axis: "col" | "row", index: number): number[] {
  const out = new Set<number>();
  for (const r of S.sel.ranges.map(normRange)) {
    const whole = axis === "col" ? r.r1 === 0 && r.r2 === MAX_ROWS - 1 : r.c1 === 0 && r.c2 === MAX_COLS - 1;
    if (!whole) continue;
    const [a, b] = axis === "col" ? [r.c1, r.c2] : [r.r1, r.r2];
    if (index >= a && index <= b) for (let i = a; i <= b; i++) out.add(i);
  }
  if (!out.size) out.add(index);
  return [...out];
}

/** Double-clicking the fill handle fills down as far as the data in the next column. */
function fillDown() {
  const r = curRange();
  const sheet = S.wb.sheet;
  const has = (row: number, col: number) => {
    const c = sheet.cells.get(key(row, col));
    return !!c && (c.v !== undefined || c.f !== undefined);
  };
  const side = r.c1 > 0 && has(r.r2 + 1, r.c1 - 1) ? r.c1 - 1 : has(r.r2 + 1, r.c2 + 1) ? r.c2 + 1 : -1;
  if (side < 0) return;
  let end = r.r2 + 1;
  while (has(end + 1, side)) end++;
  gridHooks.fill(r, { ...r, r2: end });
}

let tip: HTMLElement | null = null;
function showResizeTip(x: number, y: number, text: string) {
  if (!tip) {
    tip = document.createElement("div");
    tip.className = "grid-tip";
    document.body.append(tip);
  }
  tip.textContent = text;
  tip.style.left = `${x + 12}px`;
  tip.style.top = `${y + 14}px`;
}
function hideResizeTip() {
  tip?.remove();
  tip = null;
}

let noteTip: HTMLElement | null = null;
let noteKey = -1;
function showNoteTip(hit: Hit, e: MouseEvent) {
  if (hit.area !== "cell") return hideNoteTip();
  const k = key(hit.row, hit.col);
  const c = S.wb.sheet.cells.get(k);
  if (!c?.note && !c?.link) return hideNoteTip();
  if (noteKey === k && noteTip) return;
  hideNoteTip();
  noteKey = k;
  noteTip = document.createElement("div");
  noteTip.className = "note-tip";
  noteTip.textContent = c.note ?? `${c.link}\nCtrl+click to open`;
  noteTip.style.left = `${e.clientX + 14}px`;
  noteTip.style.top = `${e.clientY + 10}px`;
  document.body.append(noteTip);
}
function hideNoteTip() {
  noteTip?.remove();
  noteTip = null;
  noteKey = -1;
}

/** Keyboard focus goes to a hidden text box so typing and paste reach the grid. */
export function focusGrid() {
  const input = document.getElementById("grid-input") as HTMLTextAreaElement | null;
  if (input && document.activeElement !== input) input.focus({ preventScroll: true });
}

void expandForMerges;
