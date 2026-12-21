// Reading and writing Excel workbooks (.xlsx) with ExcelJS. What ExcelJS doesn't cover (charts, data rules,
// sparklines, spilling formulas and names) is read and written by xlsxparts.ts.
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { inRange, key, parseRange, rangeAddr, unkey, type Range } from "../engine/address";
import { usesArrayFn } from "../engine/evaluator";
import { parseFormula } from "../engine/parser";
import { CellError, isErr, type Scalar } from "../engine/values";
import { Workbook, mightSpill, newSheet, uid, type BorderSide, type Cell, type CellStyle, type Chart, type CondRule, type IconSet, type Sheet } from "../engine/workbook";
import { asBlock } from "../features/chartrefs";
import { ICON_SETS, iconCount } from "../features/icons";
import { fromExcel, toExcel, withoutTables } from "./formulatext";
import { addParts, placeChart, readParts, type CondXml } from "./xlsxparts";
import type { PaperSize } from "../../shared/types";

/** Where versions before 0.3 kept their charts. */
const OLD_CHARTS_PART = "asd/charts.json";

const THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];
const INDEXED: Record<number, string> = { 8: "000000", 9: "FFFFFF", 10: "FF0000", 11: "00FF00", 12: "0000FF", 13: "FFFF00", 14: "FF00FF", 15: "00FFFF", 64: "000000" };

const PAPER: Record<number, PaperSize> = { 1: "Letter", 5: "Legal", 8: "A3", 9: "A4", 11: "A5" };
const PAPER_ID: Record<PaperSize, number> = { Letter: 1, Legal: 5, A3: 8, A4: 9, A5: 11 };

type XColor = Partial<ExcelJS.Color> & { theme?: number; tint?: number; indexed?: number };

function tint(hex: string, t: number) {
  const c = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  const out = c.map((v) => Math.round(t < 0 ? v * (1 + t) : v + (255 - v) * t));
  return out.map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, "0")).join("");
}

function colorFrom(c: XColor | undefined): string | undefined {
  if (!c) return undefined;
  let hex: string | undefined;
  if (c.argb) hex = c.argb.length === 8 ? c.argb.slice(2) : c.argb;
  else if (c.theme !== undefined) hex = THEME[c.theme];
  else if (c.indexed !== undefined) hex = INDEXED[c.indexed];
  if (!hex) return undefined;
  if (c.tint) hex = tint(hex, c.tint);
  return "#" + hex.toLowerCase();
}

const argb = (hex: string) => ({ argb: "FF" + hex.replace("#", "").toUpperCase() });

// ---------- read ----------

function excelDateToSerial(d: Date): number {
  return (d.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
}

function readValue(v: ExcelJS.CellValue): { v?: Scalar; f?: string; link?: string } {
  if (v === null || v === undefined) return {};
  if (typeof v === "number" || typeof v === "string" || typeof v === "boolean") return { v };
  if (v instanceof Date) return { v: excelDateToSerial(v) };
  const o = v as unknown as Record<string, unknown>;
  if ("richText" in o && Array.isArray(o.richText)) return { v: (o.richText as { text: string }[]).map((r) => r.text).join("") };
  if ("hyperlink" in o) {
    const text = o.text as unknown;
    const t = typeof text === "string" ? text : text && typeof text === "object" && "richText" in (text as object) ? ((text as { richText: { text: string }[] }).richText.map((r) => r.text).join("")) : String(o.hyperlink);
    return { v: t, link: String(o.hyperlink) };
  }
  if ("error" in o) return { v: String(o.error) };
  return {};
}

function readStyle(cell: ExcelJS.Cell): CellStyle | undefined {
  const s: CellStyle = {};
  const f = cell.font;
  if (f) {
    if (f.bold) s.bold = true;
    if (f.italic) s.italic = true;
    if (f.underline) s.underline = true;
    if (f.strike) s.strike = true;
    if (f.name && !/^(Calibri|Aptos Narrow)$/i.test(f.name)) s.font = f.name;
    if (f.size && f.size !== 11) s.size = f.size;
    const col = colorFrom(f.color as XColor);
    if (col && col !== "#000000") s.color = col;
  }
  const fill = cell.fill as ExcelJS.FillPattern | undefined;
  if (fill && fill.type === "pattern" && fill.pattern === "solid") {
    const col = colorFrom(fill.fgColor as XColor);
    if (col) s.fill = col;
  }
  const a = cell.alignment;
  if (a) {
    if (a.horizontal === "left" || a.horizontal === "center" || a.horizontal === "right") s.align = a.horizontal;
    else if (a.horizontal === "centerContinuous") s.align = "center";
    if (a.vertical === "top" || a.vertical === "middle") s.valign = a.vertical;
    if (a.wrapText) s.wrap = true;
    if (a.indent) s.indent = a.indent;
  }
  if (cell.numFmt && cell.numFmt !== "General") s.numFmt = cell.numFmt;
  const b = cell.border;
  if (b) {
    const side = (x: Partial<ExcelJS.Border> | undefined): BorderSide | undefined => {
      if (!x || !x.style) return undefined;
      const style = x.style === "thick" ? "thick" : x.style === "medium" || x.style === "mediumDashed" ? "medium" : x.style === "double" ? "double" : x.style === "dashed" || x.style === "dashDot" ? "dashed" : x.style === "dotted" || x.style === "hair" ? "dotted" : "thin";
      return { style, color: colorFrom(x.color as XColor) };
    };
    const border = { top: side(b.top), bottom: side(b.bottom), left: side(b.left), right: side(b.right) };
    if (border.top || border.bottom || border.left || border.right) {
      s.border = Object.fromEntries(Object.entries(border).filter(([, v]) => v)) as CellStyle["border"];
    }
  }
  return Object.keys(s).length ? s : undefined;
}

/** The text a "contains", "begins" or "ends" rule looks for, or null when it comes from another cell. */
function ruleText(raw: CondXml | undefined, formula: string | undefined): string | null {
  if (raw?.text !== undefined) return raw.text;
  const m = /"((?:[^"]|"")*)"/.exec(formula ?? "");
  return m ? m[1].replace(/""/g, '"') : null;
}

function readCond(ws: ExcelJS.Worksheet, raw: Map<number, CondXml>, lost: Set<string>): CondRule[] {
  const out: { priority: number; rule: CondRule }[] = [];
  const list = (ws as unknown as { conditionalFormattings?: { ref: string; rules: Record<string, unknown>[] }[] }).conditionalFormattings ?? [];
  for (const cf of list) {
    const range = cf.ref;
    for (const r of cf.rules) {
      const st = r.style as { font?: { color?: XColor; bold?: boolean }; fill?: { bgColor?: XColor; fgColor?: XColor } } | undefined;
      const style: CellStyle = {};
      const fc = colorFrom(st?.font?.color);
      if (fc) style.color = fc;
      if (st?.font?.bold) style.bold = true;
      const bg = colorFrom(st?.fill?.bgColor ?? st?.fill?.fgColor);
      if (bg) style.fill = bg;
      const id = uid("cf");
      const formulae = (r.formulae as string[] | undefined) ?? [];
      const priority = Number(r.priority ?? 0);
      const x = raw.get(priority);
      const type = x?.type ?? String(r.type);
      const add = (rule: CondRule) => out.push({ priority, rule });
      const byFormula = () => {
        if (formulae[0]) add({ id, range, type: "formula", formula: fromExcel(formulae[0]), style });
        else lost.add("Some conditional formatting");
      };
      switch (type) {
        case "cellIs": {
          const ops: Record<string, "gt" | "lt" | "between" | "eq" | "ne" | "ge" | "le"> = { greaterThan: "gt", lessThan: "lt", between: "between", equal: "eq", notEqual: "ne", greaterThanOrEqual: "ge", lessThanOrEqual: "le" };
          const op = ops[String(r.operator)];
          if (op) add({ id, range, type: "cell", op, a: formulaeText(formulae[0]), b: formulae[1] ? formulaeText(formulae[1]) : undefined, style });
          else lost.add("Some conditional formatting");
          break;
        }
        case "containsText":
        case "beginsWith":
        case "endsWith": {
          const text = ruleText(x, formulae[0]);
          if (text === null) byFormula();
          else add({ id, range, type: "text", op: type === "beginsWith" ? "begins" : type === "endsWith" ? "ends" : "contains", a: text, style });
          break;
        }
        case "containsBlanks":
          add({ id, range, type: "blank", style });
          break;
        case "containsErrors":
          add({ id, range, type: "error", style });
          break;
        case "expression":
          if (/^LEN\(TRIM\([A-Z]+\d+\)\)=0$/i.test(formulae[0] ?? "")) add({ id, range, type: "blank", style });
          else if (/^ISERROR\([A-Z]+\d+\)$/i.test(formulae[0] ?? "")) add({ id, range, type: "error", style });
          else byFormula();
          break;
        case "top10":
          add({ id, range, type: r.bottom ? "bottom" : "top", n: Number(r.rank ?? 10), percent: !!r.percent, style });
          break;
        case "aboveAverage":
          add({ id, range, type: r.aboveAverage === false ? "belowAvg" : "aboveAvg", style });
          break;
        case "duplicateValues":
          add({ id, range, type: "duplicate", style });
          break;
        case "uniqueValues":
          add({ id, range, type: "unique", style });
          break;
        case "dataBar": {
          const color = colorFrom((r.color as XColor) ?? undefined) ?? "#638ec6";
          add({ id, range, type: "dataBar", color });
          break;
        }
        case "colorScale": {
          const colors = ((r.color as XColor[]) ?? []).map((c) => colorFrom(c) ?? "#ffffff");
          if (colors.length >= 2) add({ id, range, type: "colorScale", colors });
          break;
        }
        case "iconSet": {
          const want = String(r.iconSet ?? "").replace(/^(3TrafficLights)?$/, "3TrafficLights1");
          // Sets that only differ in colour or shape use the nearest one here.
          const near = want.replace(/^(\d)Arrows.*$/, "$1Arrows").replace(/^3(TrafficLights2|Signs)$/, "3TrafficLights1").replace("3Symbols", "3Symbols2").replace("3Symbols22", "3Symbols2").replace("4RedToBlack", "4Rating").replace("4TrafficLights", "4Rating").replace("5Rating", "5Quarters");
          const set = ICON_SETS.find((s) => s.set === near)?.set as IconSet | undefined;
          if (!set) {
            lost.add("Some conditional formatting");
            break;
          }
          const cfvo = (r.cfvo as { type: string; value?: number }[] | undefined) ?? [];
          if (near !== want || cfvo.some((v, i) => i && (v.type !== "percent" || Math.abs(Number(v.value) - (100 * i) / cfvo.length) > 1))) lost.add("Some icon settings in conditional formatting");
          add({ id, range, type: "icons", set, reverse: !!r.reverse || undefined });
          break;
        }
        default:
          byFormula();
      }
    }
  }
  // Excel's first rule wins; here the last one does.
  return out.sort((a, b) => b.priority - a.priority).map((x) => x.rule);
}

function formulaeText(f: string | undefined) {
  if (f === undefined) return "";
  const t = f.trim();
  if (/^"(.*)"$/.test(t)) return t.slice(1, -1);
  if (/^-?\d+(\.\d+)?$/.test(t)) return t;
  return "=" + fromExcel(t);
}



/** Whether a plain formula from a file has to be held to one value: Excel marks the ones that may spill. */
function needsOne(f: string): boolean {
  if (!mightSpill(f)) return false;
  try {
    return !usesArrayFn(parseFormula(f));
  } catch {
    return false;
  }
}

export async function readXlsx(data: ArrayBuffer, defaults: { font: string; size: number }): Promise<Workbook> {
  const zip = await JSZip.loadAsync(data);
  const parts = await readParts(zip);
  const xw = new ExcelJS.Workbook();
  await xw.xlsx.load(parts.changed ? await zip.generateAsync({ type: "arraybuffer", compression: "STORE" }) : data);
  const wb = new Workbook({ defaultFont: defaults.font, defaultFontSize: defaults.size });
  // The workbook's own default font (Normal style), so cells without a font look right.
  let charts: Record<string, Chart[]> = {};
  try {
    const part = zip.file(OLD_CHARTS_PART);
    if (part) charts = JSON.parse(await part.async("string"));
  } catch {
    /* no charts */
  }
  wb.transact("Open", () => {
    xw.eachSheet((ws) => {
      if ((ws as unknown as { type?: string }).type === "chartsheet") return;
      const sh = newSheet(ws.name);
      wb.sheets.push(sh);
      if ((ws.state as string) === "hidden") sh.hidden = "hidden";
      if ((ws.state as string) === "veryHidden") sh.hidden = "very";
      const extra = parts.sheets.get(ws.name);
      /** Areas filled by a formula in their first cell: the saved results are worked out again instead. */
      const filled: Range[] = [];
      const tab = colorFrom(ws.properties?.tabColor as XColor | undefined);
      if (tab) sh.tabColor = tab;
      const view = ws.views?.[0] as Partial<ExcelJS.WorksheetViewFrozen> & { showGridLines?: boolean } | undefined;
      if (view) {
        if (view.state === "frozen") sh.freeze = { rows: view.ySplit ?? 0, cols: view.xSplit ?? 0 };
        if (view.showGridLines === false) sh.showGrid = false;
      }
      const dcw = ws.properties?.defaultColWidth;
      if (dcw) sh.defaultColWidth = Math.round(dcw * 7 + 5);
      const drh = ws.properties?.defaultRowHeight;
      if (drh && Math.abs(drh - 15) > 0.5) sh.defaultRowHeight = Math.round((drh * 4) / 3);
      const colCount = Math.min(ws.columnCount || 0, 16384);
      for (let c = 1; c <= colCount; c++) {
        const col = ws.getColumn(c);
        if (col.width) sh.colWidths.set(c - 1, Math.round(col.width * 7 + 5));
        if (col.hidden) sh.hiddenCols.add(c - 1);
      }
      ws.eachRow({ includeEmpty: true }, (row, rn) => {
        if (row.height && (row as unknown as { customHeight?: boolean }).customHeight !== false) {
          const px = Math.round((row.height * 4) / 3);
          if (Math.abs(px - sh.defaultRowHeight) > 1) sh.rowHeights.set(rn - 1, px);
        }
        if (row.hidden) sh.hiddenRows.add(rn - 1);
        row.eachCell({ includeEmpty: false }, (cell, cn) => {
          if (cell.isMerged && cell.master !== cell) {
            const s = readStyle(cell);
            if (s) sh.cells.set(key(rn - 1, cn - 1), { s });
            return;
          }
          const out: Cell = {};
          let formula: string | undefined;
          try {
            formula = cell.type === ExcelJS.ValueType.Formula ? cell.formula : undefined;
          } catch {
            formula = undefined;
          }
          if (formula) {
            out.f = withoutTables(fromExcel(formula), parts.tables, { sheet: ws.name, row: rn - 1, col: cn - 1 });
            const fv = cell.value as { shareType?: string; ref?: string } | null;
            if (fv?.shareType === "array") {
              const area = fv.ref ? parseRange(fv.ref) : null;
              if (area) filled.push(area);
            } else if (needsOne(out.f)) out.one = true;
          } else if (!filled.some((a) => inRange(a, rn - 1, cn - 1))) {
            const r = readValue(cell.value);
            if (r.v !== undefined) out.v = r.v;
            if (r.link) out.link = r.link;
          }
          if (cell.value instanceof Date && !cell.numFmt) out.s = { numFmt: "dd/mm/yyyy" };
          const s = readStyle(cell);
          if (s) out.s = { ...(out.s ?? {}), ...s };
          const note = cell.note as string | { texts?: { text: string }[] } | undefined;
          if (note) out.note = typeof note === "string" ? note : (note.texts ?? []).map((t) => t.text).join("");
          if (!out.link && cell.hyperlink) out.link = cell.hyperlink;
          if (out.v !== undefined || out.f !== undefined || out.s || out.note || out.link) sh.cells.set(key(rn - 1, cn - 1), out);
        });
      });
      const merges = ((ws.model as unknown as { merges?: string[] }).merges ?? []) as string[];
      for (const m of merges) {
        const r = parseRange(m);
        if (r) sh.merges.push(r);
      }
      sh.cond = readCond(ws, extra?.cond ?? new Map(), parts.lost);
      sh.validations = extra?.validations ?? [];
      sh.sparklines = extra?.sparklines ?? [];
      const af = ws.autoFilter as string | { from: string | { row: number; column: number }; to: string | { row: number; column: number } } | undefined;
      if (af) {
        const text = typeof af === "string" ? af : `${typeof af.from === "string" ? af.from : ""}:${typeof af.to === "string" ? af.to : ""}`;
        const r = parseRange(text);
        if (r) sh.filter = { range: r, hidden: {} };
      }
      const ps = ws.pageSetup;
      if (ps) {
        if (ps.orientation) sh.print.orientation = ps.orientation;
        if (ps.paperSize && PAPER[ps.paperSize]) sh.print.size = PAPER[ps.paperSize];
        const m = ps.margins;
        if (m) sh.print.margins = { top: m.top * 25.4, right: m.right * 25.4, bottom: m.bottom * 25.4, left: m.left * 25.4 };
        if (ps.printArea) sh.print.area = ps.printArea.replace(/\$/g, "").split("!").pop();
        if ((ps as { showGridLines?: boolean }).showGridLines) sh.print.gridlines = true;
        if (ps.fitToPage) sh.print.fitWidth = true;
      }
      if (extra?.charts.length) sh.charts = extra.charts.map(({ chart, anchor }) => ({ ...chart, ...placeChart(sh, anchor), id: uid("ch") }));
      else if (charts[ws.name]) sh.charts = charts[ws.name].map((c) => ({ ...c, id: uid("ch") }));
    });
    for (const [name, def] of parts.names) wb.names.set(name.toUpperCase(), withoutTables(fromExcel(def), parts.tables));
    if (!wb.sheets.length) wb.sheets.push(newSheet("Sheet1"));
  });
  wb.active = Math.max(0, Math.min(wb.sheets.length - 1, (xw.views?.[0] as { activeTab?: number } | undefined)?.activeTab ?? 0));
  wb.props = { title: xw.title, author: xw.creator };
  wb.lost = [...parts.lost];
  wb.showActive();
  wb.clearHistory();
  wb.invalidate();
  for (const sh of wb.sheets) sh.charts = sh.charts.map((c) => asBlock(wb, sh, c));
  return wb;
}

// ---------- write ----------

function writeStyle(xc: ExcelJS.Cell, s: CellStyle, defaults: { font: string; size: number }) {
  const font: Partial<ExcelJS.Font> = {};
  if (s.bold) font.bold = true;
  if (s.italic) font.italic = true;
  if (s.underline) font.underline = true;
  if (s.strike) font.strike = true;
  if (s.color) font.color = argb(s.color);
  font.name = s.font ?? defaults.font;
  font.size = s.size ?? defaults.size;
  xc.font = font;
  if (s.fill) xc.fill = { type: "pattern", pattern: "solid", fgColor: argb(s.fill), bgColor: argb(s.fill) };
  if (s.align || s.valign || s.wrap || s.indent) {
    xc.alignment = {
      horizontal: s.align,
      vertical: s.valign,
      wrapText: s.wrap || undefined,
      indent: s.indent || undefined,
    };
  }
  if (s.numFmt) xc.numFmt = s.numFmt;
  if (s.border) {
    const side = (b?: BorderSide): Partial<ExcelJS.Border> | undefined => (b ? { style: b.style as ExcelJS.BorderStyle, color: argb(b.color ?? "#000000") } : undefined);
    xc.border = { top: side(s.border.top), bottom: side(s.border.bottom), left: side(s.border.left), right: side(s.border.right) };
  }
}

function writeCond(ws: ExcelJS.Worksheet, rules: CondRule[]) {
  const dxf = (s: CellStyle) => ({
    font: s.color || s.bold ? { color: s.color ? argb(s.color) : undefined, bold: s.bold } : undefined,
    fill: s.fill ? { type: "pattern", pattern: "solid", bgColor: argb(s.fill) } : undefined,
  });
  const operand = (t: string) => (t.startsWith("=") ? toExcel(t.slice(1)) : /^-?\d+(\.\d+)?$/.test(t.trim()) ? t.trim() : `"${t.replace(/"/g, '""')}"`);
  // The last rule wins here, and the one with the lowest priority number in Excel.
  let priority = rules.length;
  for (const r of rules) {
    const top = r.range.split(/[ :,]/)[0].replace(/\$/g, "");
    let rule: Record<string, unknown> | null = null;
    switch (r.type) {
      case "cell": {
        const ops = { gt: "greaterThan", lt: "lessThan", between: "between", eq: "equal", ne: "notEqual", ge: "greaterThanOrEqual", le: "lessThanOrEqual" };
        rule = { type: "cellIs", operator: ops[r.op], formulae: r.op === "between" ? [operand(r.a), operand(r.b ?? "")] : [operand(r.a)], style: dxf(r.style) };
        break;
      }
      case "text": {
        const first = top;
        const t = r.a.replace(/"/g, '""');
        const formula = r.op === "begins" ? `LEFT(${first},LEN("${t}"))="${t}"` : r.op === "ends" ? `RIGHT(${first},LEN("${t}"))="${t}"` : `NOT(ISERROR(SEARCH("${t}",${first})))`;
        rule = { type: "containsText", operator: r.op === "begins" ? "beginsWith" : r.op === "ends" ? "endsWith" : "containsText", text: r.a, formulae: [formula], style: dxf(r.style) };
        break;
      }
      case "top":
      case "bottom":
        rule = { type: "top10", rank: r.n, percent: !!r.percent, bottom: r.type === "bottom", style: dxf(r.style) };
        break;
      case "aboveAvg":
      case "belowAvg":
        rule = { type: "aboveAverage", aboveAverage: r.type === "aboveAvg", style: dxf(r.style) };
        break;
      case "duplicate":
        rule = { type: "duplicateValues", style: dxf(r.style) };
        break;
      case "unique":
        rule = { type: "uniqueValues", style: dxf(r.style) };
        break;
      case "blank":
        rule = { type: "expression", formulae: [`LEN(TRIM(${top}))=0`], style: dxf(r.style) };
        break;
      case "error":
        rule = { type: "expression", formulae: [`ISERROR(${top})`], style: dxf(r.style) };
        break;
      case "formula":
        rule = { type: "expression", formulae: [toExcel(r.formula)], style: dxf(r.style) };
        break;
      case "icons":
        rule = { type: "iconSet", iconSet: r.set, reverse: !!r.reverse, cfvo: Array.from({ length: iconCount(r.set) }, (_, i) => ({ type: "percent", value: Math.round((100 * i) / iconCount(r.set)) })) };
        break;
      case "dataBar":
        rule = { type: "dataBar", minLength: 0, maxLength: 100, cfvo: [{ type: "min" }, { type: "max" }], color: argb(r.color) };
        break;
      case "colorScale":
        rule = {
          type: "colorScale",
          cfvo: r.colors.length === 3 ? [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }] : [{ type: "min" }, { type: "max" }],
          color: r.colors.map(argb),
        };
        break;
    }
    if (rule) ws.addConditionalFormatting({ ref: r.range.replace(/[ ,]+/g, " "), rules: [{ priority: priority--, ...rule } as unknown as ExcelJS.ConditionalFormattingRule] });
  }
}

export async function writeXlsx(wb: Workbook): Promise<Uint8Array> {
  const xw = new ExcelJS.Workbook();
  xw.creator = wb.props.author || "A.S.D Excel";
  xw.created = new Date();
  xw.modified = new Date();
  const defaults = { font: wb.opts.defaultFont, size: wb.opts.defaultFontSize };
  for (const sh of wb.sheets) {
    const ws = xw.addWorksheet(sh.name, {
      state: sh.hidden === "very" ? "veryHidden" : sh.hidden ?? "visible",
      properties: { tabColor: sh.tabColor ? argb(sh.tabColor) : undefined, defaultRowHeight: (sh.defaultRowHeight * 3) / 4 } as Partial<ExcelJS.WorksheetProperties>,
      views: [sh.freeze.rows || sh.freeze.cols
        ? { state: "frozen", xSplit: sh.freeze.cols, ySplit: sh.freeze.rows, showGridLines: sh.showGrid }
        : { showGridLines: sh.showGrid }],
    });
    if (sh.defaultColWidth !== 72) ws.properties.defaultColWidth = Math.max(1, (sh.defaultColWidth - 5) / 7);
    for (const [c, px] of sh.colWidths) ws.getColumn(c + 1).width = Math.max(0.5, Math.round(((px - 5) / 7) * 100) / 100);
    for (const c of sh.hiddenCols) ws.getColumn(c + 1).hidden = true;
    for (const [r, px] of sh.rowHeights) ws.getRow(r + 1).height = Math.round(px * 0.75 * 100) / 100;
    for (const r of sh.hiddenRows) ws.getRow(r + 1).hidden = true;
    const keys = [...sh.cells.keys()].sort((a, b) => a - b);
    for (const k of keys) {
      const cell = sh.cells.get(k)!;
      const { row, col } = unkey(k);
      const xc = ws.getCell(row + 1, col + 1);
      if (cell.f !== undefined) {
        const res = wb.value(sh, row, col);
        const result = isErr(res) ? { error: ["#CIRC!", "#CALC!", "#SPILL!"].includes((res as CellError).code) ? "#VALUE!" : (res as CellError).code } : res ?? undefined;
        const area = wb.spillAt(sh, row, col)?.area;
        const spills = !cell.one && (!!area || (isErr(res) && res.code === "#SPILL!") || (mightSpill(cell.f) && !needsOne(cell.f)));
        xc.value = (spills
          ? { formula: toExcel(cell.f), result, shareType: "array", ref: rangeAddr(area ?? { r1: row, c1: col, r2: row, c2: col }) }
          : { formula: toExcel(cell.f), result }) as ExcelJS.CellFormulaValue;
      } else if (cell.link && typeof cell.v === "string") {
        xc.value = { text: cell.v, hyperlink: cell.link };
      } else if (cell.v !== undefined) {
        xc.value = cell.v as ExcelJS.CellValue;
      }
      if (cell.s) writeStyle(xc, cell.s, defaults);
      if (cell.note) xc.note = cell.note;
    }
    // The results that fill the cells around a formula, for programs that show a file without calculating it.
    for (const [k, x] of wb.spillMap(sh) ?? []) {
      if (k === x.anchor) continue;
      const { row, col } = unkey(k);
      const xc = ws.getCell(row + 1, col + 1);
      xc.value = (isErr(x.v) ? { error: x.v.code } : x.v) as ExcelJS.CellValue;
      const fmt = wb.numFmt(sh, row, col);
      if (fmt && !sh.cells.get(k)?.s?.numFmt) xc.numFmt = fmt;
    }
    for (const m of sh.merges) {
      try {
        ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1);
      } catch {
        /* overlapping merge */
      }
    }
    if (sh.cond.length) writeCond(ws, sh.cond);
    if (sh.filter) ws.autoFilter = rangeAddr(sh.filter.range);
    const p = sh.print;
    ws.pageSetup = {
      ...ws.pageSetup,
      orientation: p.orientation,
      paperSize: PAPER_ID[p.size] as ExcelJS.PageSetup["paperSize"],
      margins: { top: p.margins.top / 25.4, bottom: p.margins.bottom / 25.4, left: p.margins.left / 25.4, right: p.margins.right / 25.4, header: 0.3, footer: 0.3 },
      fitToPage: p.fitWidth,
      fitToWidth: p.fitWidth ? 1 : undefined,
      fitToHeight: p.fitWidth ? 0 : undefined,
      showGridLines: p.gridlines,
      printArea: p.area,
    } as ExcelJS.PageSetup;
    if (p.header || p.footer) {
      ws.headerFooter.oddHeader = p.header ? `&C${p.header.replace(/\{PAGE\}/g, "&P").replace(/\{PAGES\}/g, "&N")}` : "";
      ws.headerFooter.oddFooter = p.footer ? `&C${p.footer.replace(/\{PAGE\}/g, "&P").replace(/\{PAGES\}/g, "&N")}` : "";
    }
  }
  (xw as unknown as { views: unknown[] }).views = [{ activeTab: wb.active, firstSheet: 0, visibility: "visible", x: 0, y: 0, width: 28800, height: 16000 }];
  const buf = await xw.xlsx.writeBuffer();
  return addParts(wb, buf as ArrayBuffer);
}
