// CSV / tab-separated text and HTML (export and the print layout).
import { addr, colName, key, normRange, parseRange, type Range } from "../engine/address";
import { formatValue, parseInput } from "../engine/format";
import { isErr } from "../engine/values";
import { condFor } from "../features/condformat";
import { iconSvg } from "../features/icons";
import { sparkSvg } from "../features/sparkdata";
import { Workbook, newSheet, type CellStyle, type Sheet } from "../engine/workbook";

/** Splits delimited text, honouring quoted fields with delimiters or line breaks. */
export function parseDelimitedText(text: string, delim: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let q = false;
  let wasQuoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          cell += '"';
          i++;
        } else q = false;
      } else cell += ch;
    } else if (ch === '"' && cell === "" && !wasQuoted) {
      q = true;
      wasQuoted = true;
    } else if (ch === delim) {
      row.push(cell);
      cell = "";
      wasQuoted = false;
    } else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
      wasQuoted = false;
    } else cell += ch;
  }
  if (cell !== "" || row.length) {
    row.push(cell);
    rows.push(row);
  }
  return rows;
}

/** Picks the delimiter used by a CSV file (comma, semicolon, tab or pipe). */
export function sniffDelimiter(text: string): string {
  const sample = text.split(/\r?\n/).slice(0, 10).join("\n");
  const counts = [",", ";", "\t", "|"].map((d) => ({ d, n: sample.split(d).length }));
  counts.sort((a, b) => b.n - a.n);
  return counts[0].n > 1 ? counts[0].d : ",";
}

/** Fills a sheet from delimited text, converting numbers and dates. */
export function fillSheetFromText(wb: Workbook, sh: Sheet, text: string, delim: string, currency = "£") {
  const rows = parseDelimitedText(text, delim);
  rows.forEach((line, r) => line.forEach((t, c) => {
    if (t === "") return;
    if (t.startsWith("=") && t.length > 1) {
      sh.cells.set(key(r, c), { f: t.slice(1) });
      return;
    }
    const p = parseInput(t, currency);
    if (p.value === null) return;
    sh.cells.set(key(r, c), p.format ? { v: p.value, s: { numFmt: p.format } } : { v: p.value });
  }));
  // Widen columns to fit (roughly) so the data is readable straight away.
  const widths: number[] = [];
  rows.slice(0, 200).forEach((line) => line.forEach((t, c) => (widths[c] = Math.max(widths[c] ?? 0, t.length))));
  widths.forEach((w, c) => {
    const px = Math.min(400, Math.max(64, Math.round(w * 7.2 + 12)));
    if (px > 72) sh.colWidths.set(c, px);
  });
  void wb;
}

export function readDelimited(text: string, name: string, delim?: string, currency = "£", defaults = { font: "Aptos Narrow", size: 11 }): Workbook {
  const wb = new Workbook({ defaultFont: defaults.font, defaultFontSize: defaults.size });
  const sheetName = name.replace(/\.[^.]+$/, "").slice(0, 31).replace(/[\\/?*[\]:]/g, "_") || "Sheet1";
  wb.transact("Open", () => {
    const sh = newSheet(sheetName);
    wb.sheets.push(sh);
    fillSheetFromText(wb, sh, text, delim ?? sniffDelimiter(text), currency);
  });
  wb.clearHistory();
  wb.invalidate();
  return wb;
}

function csvField(s: string, delim: string) {
  return s.includes(delim) || /["\r\n]/.test(s) || /^\s|\s$/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

/** The active sheet as CSV/TSV: values as displayed (formulas become their results). */
export function writeDelimited(wb: Workbook, sh: Sheet, delim: string): string {
  const r = wb.contentRange(sh);
  if (!r) return "";
  const lines: string[] = [];
  for (let row = 0; row <= r.r2; row++) {
    const out: string[] = [];
    for (let col = 0; col <= r.c2; col++) {
      const v = wb.value(sh, row, col);
      const fmt = wb.numFmt(sh, row, col);
      // Keep full precision for plain numbers; use the display text for dates, percentages and currency.
      const text = typeof v === "number" && (!fmt || /^(General|0|0\.0+|#,##0(\.0+)?)$/i.test(fmt)) ? String(v) : formatValue(v, fmt).text;
      out.push(csvField(text, delim));
    }
    while (out.length && out[out.length - 1] === "") out.pop();
    lines.push(out.join(delim));
  }
  return lines.join("\r\n") + "\r\n";
}

// ---------- HTML (export and printing) ----------

function esc(s: string) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function borderCss(b: CellStyle["border"]) {
  if (!b) return "";
  const side = (name: string, s?: { style: string; color?: string }) => {
    if (!s) return "";
    const w = s.style === "thick" ? 3 : s.style === "medium" ? 2 : s.style === "double" ? 3 : 1;
    const style = s.style === "dashed" ? "dashed" : s.style === "dotted" ? "dotted" : s.style === "double" ? "double" : "solid";
    return `border-${name}:${w}px ${style} ${s.color ?? "#000"};`;
  };
  return side("top", b.top) + side("right", b.right) + side("bottom", b.bottom) + side("left", b.left);
}

export interface HtmlOptions {
  gridlines?: boolean;
  headings?: boolean;
  /** Limit to this range. */
  range?: Range;
  /** Wrap in a full HTML page. */
  page?: boolean;
  title?: string;
}

/** Renders a sheet (or range) as an HTML table with the cell formatting. */
export function sheetToHtml(wb: Workbook, sh: Sheet, opts: HtmlOptions = {}): string {
  const content = wb.contentRange(sh);
  const used = wb.used(sh);
  const r: Range = opts.range ? normRange(opts.range) : { r1: 0, c1: 0, r2: Math.max(content?.r2 ?? 0, 0), c2: Math.max(content?.c2 ?? 0, Math.min(used.cols - 1, (content?.c2 ?? 0))) };
  const covered = new Set<number>();
  const mergeAt = new Map<number, Range>();
  for (const m of sh.merges) {
    mergeAt.set(key(m.r1, m.c1), m);
    for (let rr = m.r1; rr <= m.r2; rr++) for (let cc = m.c1; cc <= m.c2; cc++) if (rr !== m.r1 || cc !== m.c1) covered.add(key(rr, cc));
  }
  const font = `"${wb.opts.defaultFont}", "Aptos Narrow", Calibri, Arial, sans-serif`;
  const grid = opts.gridlines ? "border:1px solid #c8c8c8;" : "";
  let html = `<table class="sheet-table" style="border-collapse:collapse;table-layout:fixed;font-family:${font};font-size:${wb.opts.defaultFontSize}pt">`;
  html += "<colgroup>";
  if (opts.headings) html += `<col style="width:36px">`;
  for (let c = r.c1; c <= r.c2; c++) {
    if (sh.hiddenCols.has(c)) continue;
    html += `<col style="width:${sh.colWidths.get(c) ?? sh.defaultColWidth}px">`;
  }
  html += "</colgroup>";
  if (opts.headings) {
    html += `<thead><tr><th style="${grid}background:#f2f2f2"></th>`;
    for (let c = r.c1; c <= r.c2; c++) if (!sh.hiddenCols.has(c)) html += `<th style="${grid}background:#f2f2f2;font-weight:normal;color:#555">${colName(c)}</th>`;
    html += "</tr></thead>";
  }
  html += "<tbody>";
  for (let row = r.r1; row <= r.r2; row++) {
    if (sh.hiddenRows.has(row)) continue;
    const hgt = sh.rowHeights.get(row) ?? sh.defaultRowHeight;
    html += `<tr style="height:${hgt}px">`;
    if (opts.headings) html += `<th style="${grid}background:#f2f2f2;font-weight:normal;color:#555">${row + 1}</th>`;
    for (let col = r.c1; col <= r.c2; col++) {
      if (sh.hiddenCols.has(col)) continue;
      const k = key(row, col);
      if (covered.has(k)) continue;
      const cell = sh.cells.get(k);
      const v = wb.value(sh, row, col);
      const cf = sh.cond.length ? condFor(wb, sh, row, col, v) : null;
      const s: CellStyle | undefined = cf?.style || cf?.scale ? { ...cell?.s, ...cf.style, ...(cf.scale ? { fill: cf.scale } : {}) } : cell?.s;
      const f = formatValue(v, wb.numFmt(sh, row, col));
      const align = s?.align ?? (typeof v === "number" ? "right" : typeof v === "boolean" || isErr(v) ? "center" : "left");
      const css = [
        grid,
        `text-align:${align}`,
        `vertical-align:${s?.valign === "top" ? "top" : s?.valign === "middle" ? "middle" : "bottom"}`,
        s?.wrap ? "white-space:pre-wrap;word-wrap:break-word" : "white-space:nowrap;overflow:hidden",
        s?.bold ? "font-weight:bold" : "",
        s?.italic ? "font-style:italic" : "",
        s?.underline || s?.strike ? `text-decoration:${s.underline ? "underline" : ""} ${s.strike ? "line-through" : ""}` : "",
        s?.font ? `font-family:"${s.font}"` : "",
        s?.size ? `font-size:${s.size}pt` : "",
        f.color ?? s?.color ? `color:${f.color ?? s?.color}` : "",
        s?.fill ? `background:${s.fill}` : "",
        cf?.bar ? `background:linear-gradient(90deg,${cf.bar.color},${cf.bar.color}55) no-repeat 2px center/calc(${(cf.bar.pct * 100).toFixed(1)}% - 4px) 80%${s?.fill ? `,${s.fill}` : ""}` : "",
        s?.indent ? `padding-left:${s.indent * 9 + 3}px` : "padding:0 3px",
        borderCss(s?.border),
      ].filter(Boolean).join(";");
      const m = mergeAt.get(k);
      const span = m ? ` rowspan="${m.r2 - m.r1 + 1}" colspan="${m.c2 - m.c1 + 1}"` : "";
      const text = esc(f.text);
      const spark = sh.sparklines.length ? sh.sparklines.find((x) => x.cell === addr(row, col)) : undefined;
      const icon = cf?.icon ? `<span style="float:left">${iconSvg(cf.icon)}</span>` : "";
      const chart = spark ? sparkSvg(wb, sh, spark, (sh.colWidths.get(col) ?? sh.defaultColWidth) - 8, hgt - 4) : "";
      const inner = icon + chart + (cell?.link ? `<a href="${esc(cell.link)}">${text}</a>` : text);
      html += `<td${span} style="${css}">${inner}</td>`;
    }
    html += "</tr>";
  }
  html += "</tbody></table>";
  if (!opts.page) return html;
  return `<!DOCTYPE html><html lang="en-GB"><head><meta charset="utf-8"><title>${esc(opts.title ?? sh.name)}</title>
<style>body{margin:16px;font-family:${font}} .sheet-table td{overflow:hidden;text-overflow:clip} a{color:#0563c1}</style></head><body>${html}</body></html>`;
}

/** The range to print: the print area, or everything with content. */
export function printRange(wb: Workbook, sh: Sheet): Range | null {
  if (sh.print.area) {
    const r = parseRange(sh.print.area);
    if (r) return r;
  }
  const c = wb.contentRange(sh);
  if (!c) return null;
  // Include merged cells and charts' extents.
  let r2 = c.r2;
  let c2 = c.c2;
  for (const m of sh.merges) {
    r2 = Math.max(r2, m.r2);
    c2 = Math.max(c2, m.c2);
  }
  return { r1: 0, c1: 0, r2, c2 };
}
