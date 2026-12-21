// The parts of Excel files that ExcelJS doesn't read or write: charts, data validation, sparklines,
// spilling formulas, defined names and tables. It also lists what a file holds that the app can't keep.
import JSZip from "jszip";
import { MAX_COLS, MAX_ROWS, normRange, parseRange, quoteSheet } from "../engine/address";
import { formatValue, parseInput } from "../engine/format";
import { parseRefText, uid, type Chart, type ChartSeries, type ChartType, type Sheet, type Sparkline, type Validation, type ValidationOp, type Workbook } from "../engine/workbook";
import { PALETTE, absRef, chartSeries, type CellsRef, type SeriesRef } from "../features/chartrefs";
import { fromExcel, toExcel, type ExcelTable } from "./formulatext";
import { child, children, escapeXml as esc, findAll, parseXml, type XNode } from "./xml";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM = "http://schemas.microsoft.com/office/excel/2006/main";
const SPARK_EXT = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
const EMU = 9525;

// ---------- read ----------

interface Marker {
  col: number;
  colOff: number;
  row: number;
  rowOff: number;
}
export type Anchor = { from?: Marker; to?: Marker; x?: number; y?: number; w?: number; h?: number };

/** What a conditional formatting rule says in the file, for the details ExcelJS leaves out. */
export interface CondXml {
  type: string;
  text?: string;
}

export interface SheetParts {
  charts: { chart: Chart; anchor: Anchor }[];
  validations: Validation[];
  sparklines: Sparkline[];
  /** By priority, which is different for every rule on a sheet. */
  cond: Map<number, CondXml>;
}

export interface Parts {
  sheets: Map<string, SheetParts>;
  names: [string, string][];
  tables: ExcelTable[];
  lost: Set<string>;
  /** Parts were taken out of the zip that would trip ExcelJS up. */
  changed: boolean;
}

/** "xl/worksheets/sheet1.xml" + "../drawings/drawing1.xml" → "xl/drawings/drawing1.xml" */
function resolvePath(from: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const out = from.split("/").slice(0, -1);
  for (const p of target.split("/")) {
    if (p === "..") out.pop();
    else if (p !== ".") out.push(p);
  }
  return out.join("/");
}

async function readText(zip: JSZip, path: string): Promise<string | undefined> {
  return zip.file(path)?.async("string");
}

async function readRels(zip: JSZip, path: string): Promise<Map<string, { type: string; path: string }>> {
  const at = path.lastIndexOf("/");
  const src = await readText(zip, `${path.slice(0, at)}/_rels/${path.slice(at + 1)}.rels`);
  const out = new Map<string, { type: string; path: string }>();
  if (!src) return out;
  for (const r of findAll(parseXml(src), "Relationship")) {
    out.set(r.attrs.Id, { type: r.attrs.Type?.split("/").pop() ?? "", path: r.attrs.TargetMode === "External" ? "" : resolvePath(path, r.attrs.Target ?? "") });
  }
  return out;
}

export async function readParts(zip: JSZip): Promise<Parts> {
  const out: Parts = { sheets: new Map(), names: [], tables: [], lost: new Set(), changed: false };
  const files = Object.keys(zip.files);
  const has = (re: RegExp) => files.some((f) => re.test(f));
  if (has(/vbaProject\.bin$/i)) out.lost.add("Macros");
  if (has(/^xl\/pivotTables\//i)) out.lost.add("Pivot tables (their figures stay, as plain values)");
  if (has(/^xl\/(slicers|timelines)\//i)) out.lost.add("Slicers and timelines");
  if (has(/^xl\/externalLinks\//i)) out.lost.add("Links to other workbooks");
  if (has(/^xl\/(connections\.xml|queryTables\/)|^customXml\/.*item.*DataMashup/i)) out.lost.add("Data connections and queries");
  if (has(/^xl\/chartsheets\//i)) out.lost.add("Chart sheets");
  if (has(/^xl\/threadedComments\//i)) out.lost.add("Comment threads (they become plain notes)");
  if (has(/^xl\/(activeX|ctrlProps|embeddings)\//i)) out.lost.add("Form controls and embedded objects");
  if (has(/^xl\/tables\//i)) out.lost.add("Tables (they become ordinary ranges; formulas that use them still work)");
  if (/<r>|<r /.test((await readText(zip, "xl/sharedStrings.xml")) ?? "")) out.lost.add("Different fonts within one cell");

  // The main part isn't always called workbook.xml.
  const rootRels = await readText(zip, "_rels/.rels");
  const bookPath = (rootRels && findAll(parseXml(rootRels), "Relationship").find((r) => r.attrs.Type?.endsWith("/officeDocument"))?.attrs.Target?.replace(/^\//, "")) || "xl/workbook.xml";
  const bookXml = await readText(zip, bookPath);
  if (!bookXml) return out;
  const book = child(parseXml(bookXml), "workbook");
  if (child(book, "workbookProtection")) out.lost.add("Protection");
  for (const n of findAll(child(book, "definedNames"), "definedName")) {
    const name = n.attrs.name ?? "";
    if (name.startsWith("_xl") || n.attrs.hidden === "1" || !n.text) continue;
    // A name can be repeated for one sheet; the workbook's own one is kept.
    const known = out.names.findIndex(([x]) => x.toLowerCase() === name.toLowerCase());
    if (known < 0) out.names.push([name, n.text]);
    else if (n.attrs.localSheetId === undefined) out.names[known][1] = n.text;
  }

  const rels = await readRels(zip, bookPath);
  for (const s of findAll(child(book, "sheets"), "sheet")) {
    const path = rels.get(s.attrs.id)?.path;
    const xml = path && (await readText(zip, path));
    if (!path || !xml) continue;
    const parts: SheetParts = { charts: [], validations: [], sparklines: [], cond: new Map() };
    out.sheets.set(s.attrs.name, parts);
    const split = /<\/(?:\w+:)?sheetData>|<(?:\w+:)?sheetData\s*\/>/.exec(xml);
    const cut = split ? split.index + split[0].length : 0;
    let tail = xml.slice(cut);
    const after = parseXml(tail);
    if (/\soutlineLevel(?:Row|Col)?="[1-9]/.test(xml.slice(0, cut))) out.lost.add("Row and column groups");
    if (child(after, "sheetProtection")) out.lost.add("Protection");
    for (const r of findAll(after, "cfRule")) {
      if (r.attrs.priority) parts.cond.set(+r.attrs.priority, { type: r.attrs.type, text: r.attrs.text });
    }
    for (const v of findAll(after, "dataValidation")) {
      const rule = readValidation(v);
      if (rule) parts.validations.push(rule);
    }
    for (const g of findAll(after, "sparklineGroup")) {
      const type = g.attrs.type === "column" ? "column" : g.attrs.type === "stacked" ? "winloss" : "line";
      const rgb = child(g, "colorSeries")?.attrs.rgb;
      for (const sp of findAll(g, "sparkline")) {
        const range = child(sp, "f")?.text, cell = child(sp, "sqref")?.text;
        const ref = range && parseRefText(range);
        if (!range || !cell || !ref) continue;
        const own = ref.sheet?.toLowerCase() === s.attrs.name.toLowerCase();
        parts.sparklines.push({ id: uid("sp"), type, cell, range: own ? range.slice(range.lastIndexOf("!") + 1) : range, color: rgb ? `#${rgb.slice(-6).toLowerCase()}` : "#4472c4" });
      }
    }

    const sheetRels = await readRels(zip, path);
    const rid = child(after, "drawing")?.attrs.id;
    const drawing = rid && sheetRels.get(rid)?.path;
    if (drawing) await readDrawing(zip, drawing, parts, out.lost);
    for (const r of sheetRels.values()) {
      if (r.type !== "table") continue;
      const t = child(parseXml((await readText(zip, r.path)) ?? ""), "table");
      const range = t && parseRange(t.attrs.ref ?? "");
      if (t && range) {
        out.tables.push({
          name: t.attrs.displayName ?? t.attrs.name, sheet: s.attrs.name, range: normRange(range),
          columns: findAll(child(t, "tableColumns"), "tableColumn").map((c) => c.attrs.name.replace(/_x000a_/gi, "\n").trim()),
          headerRows: +(t.attrs.headerRowCount ?? 1), totalRows: +(t.attrs.totalsRowCount ?? 0),
        });
      }
    }

    // Read here, so ExcelJS needn't: it spreads a rule for a whole column over a million cells.
    const slim = tail
      .replace(/<(\w+:)?dataValidations\b[\s\S]*?<\/(\w+:)?dataValidations>/, "")
      .replace(/<(\w+:)?drawing\b[^>]*\/>/, "");
    if (slim !== tail) {
      tail = slim;
      zip.file(path, xml.slice(0, cut) + tail);
      out.changed = true;
    }
  }
  for (const f of files) {
    if (/^xl\/(drawings\/(_rels\/)?drawing[^/]*|charts\/.*|chartsheets\/.*)$/i.test(f) && !zip.files[f]?.dir) {
      zip.remove(f);
      out.changed = true;
    }
  }
  return out;
}

const OPS: ValidationOp[] = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
const TYPES: Validation["type"][] = ["list", "whole", "decimal", "date", "time", "textLength", "custom"];

function readValidation(n: XNode): Validation | null {
  const a = n.attrs;
  const type = TYPES.find((t) => t === a.type);
  const range = a.sqref ?? child(n, "sqref")?.text;
  if (!type || !range) return null;
  const operand = (name: string): string | undefined => {
    const el = child(n, name);
    const f = (child(el, "f")?.text ?? el?.text)?.trim();
    if (!f) return undefined;
    if (type === "list" && /^"[\s\S]*"$/.test(f)) return f.slice(1, -1).replace(/""/g, '"');
    if (type !== "list" && type !== "custom" && isFinite(+f)) return type === "date" ? formatValue(+f, "dd/mm/yyyy").text : type === "time" ? formatValue(+f, "hh:mm").text : f;
    return "=" + fromExcel(f);
  };
  const first = operand("formula1");
  if (first === undefined) return null;
  const on = (v: string | undefined) => v === "1" || v === "true";
  return {
    id: uid("dv"), range, type, a: first, b: operand("formula2"),
    op: OPS.find((o) => o === a.operator) ?? "between",
    allowBlank: on(a.allowBlank),
    // Without an error message, Excel lets anything in.
    strict: !on(a.showErrorMessage) ? "information" : a.errorStyle === "warning" || a.errorStyle === "information" ? a.errorStyle : "stop",
    errorTitle: a.errorTitle, errorText: a.error, promptTitle: a.promptTitle, promptText: a.prompt,
  };
}

async function readDrawing(zip: JSZip, path: string, parts: SheetParts, lost: Set<string>) {
  const src = await readText(zip, path);
  if (!src) return;
  const root = child(parseXml(src), "wsDr");
  const rels = await readRels(zip, path);
  for (const a of root?.kids ?? []) {
    if (!/Anchor$/.test(a.name)) continue;
    if (findAll(a, "pic").length) lost.add("Pictures");
    if (findAll(a, "sp").length || findAll(a, "cxnSp").length) lost.add("Shapes and text boxes");
    for (const frame of findAll(a, "graphicFrame")) {
      const id = findAll(frame, "chart")[0]?.attrs.id;
      const rel = id ? rels.get(id) : undefined;
      const xml = rel?.type === "chart" ? await readText(zip, rel.path) : undefined;
      const chart = xml ? readChart(xml, lost) : null;
      if (!chart) {
        lost.add("Some charts of kinds the app doesn't draw");
        continue;
      }
      const marker = (n: XNode | undefined): Marker | undefined => n && {
        col: +(child(n, "col")?.text ?? 0), colOff: +(child(n, "colOff")?.text ?? 0) / EMU,
        row: +(child(n, "row")?.text ?? 0), rowOff: +(child(n, "rowOff")?.text ?? 0) / EMU,
      };
      const pos = child(a, "pos"), ext = child(a, "ext");
      parts.charts.push({ chart, anchor: {
        from: marker(child(a, "from")), to: marker(child(a, "to")),
        x: pos && +pos.attrs.x / EMU, y: pos && +pos.attrs.y / EMU, w: ext && +ext.attrs.cx / EMU, h: ext && +ext.attrs.cy / EMU,
      } });
    }
  }
}

const PLOTS: Record<string, ChartType> = {
  barChart: "column", bar3DChart: "column", lineChart: "line", line3DChart: "line", areaChart: "area", area3DChart: "area",
  pieChart: "pie", pie3DChart: "pie", ofPieChart: "pie", doughnutChart: "doughnut", scatterChart: "scatter",
};

/** Colours of Excel's standard theme, in the order charts use them. */
const ACCENTS: Record<string, string> = { accent1: "#4472c4", accent2: "#ed7d31", accent3: "#a5a5a5", accent4: "#ffc000", accent5: "#5b9bd5", accent6: "#70ad47", tx1: "#000000", bg1: "#ffffff", tx2: "#44546a", bg2: "#e7e6e6" };

function readChart(xml: string, lost: Set<string>): Chart | null {
  const chart = child(parseXml(xml), "chartSpace/chart");
  const area = child(chart, "plotArea");
  const plots = area?.kids.filter((k) => /Chart$/.test(k.name)) ?? [];
  const known = plots.filter((p) => PLOTS[p.name]);
  if (!known.length) return null;
  const first = known[0];
  let type = PLOTS[first.name];
  if (type === "column" && child(first, "barDir")?.attrs.val === "bar") type = "bar";
  if (plots.length > 1) lost.add("Charts that combine two kinds (they show as one)");
  const sers = known.flatMap((p) => children(p, "ser")).sort((a, b) => +(child(a, "order")?.attrs.val ?? 0) - +(child(b, "order")?.attrs.val ?? 0));
  const series: ChartSeries[] = [];
  const colours: (string | undefined)[] = [];
  const colourOf = (n: XNode | undefined) => {
    const fill = child(n, "spPr/solidFill") ?? child(n, "spPr/ln/solidFill");
    const rgb = child(fill, "srgbClr")?.attrs.val;
    return rgb ? `#${rgb.toLowerCase()}` : ACCENTS[child(fill, "schemeClr")?.attrs.val ?? ""];
  };
  const formula = (n: XNode | undefined) => {
    const f = findAll(n, "f")[0]?.text;
    return f && parseRefText(f) ? f : undefined;
  };
  for (const s of sers) {
    const vals = formula(child(s, "val") ?? child(s, "yVal"));
    if (!vals) {
      lost.add("Chart series that aren't one range of cells");
      continue;
    }
    const nameRef = formula(child(s, "tx"));
    series.push({ name: nameRef ? undefined : findAll(child(s, "tx"), "v")[0]?.text, nameRef, cats: formula(child(s, "cat") ?? child(s, "xVal")), vals });
    colours.push(colourOf(s));
  }
  if (!series.length) return null;
  const round = type === "pie" || type === "doughnut";
  let colors = colours;
  if (round) {
    colors = [];
    for (const p of children(sers[0], "dPt")) colors[+(child(p, "idx")?.attrs.val ?? 0)] = colourOf(p);
  }
  const custom = Array.from(colors).some((c, i) => c && c !== PALETTE[i % PALETTE.length]);
  const title = child(chart, "title");
  const typed = findAll(title, "t").map((t) => t.text).join("");
  const stack = child(first, "grouping")?.attrs.val;
  const firstRef = parseRefText(series[0].vals)!;
  return {
    id: "", type, series,
    range: firstRef.sheet ? series[0].vals.slice(series[0].vals.lastIndexOf("!") + 1).replace(/\$/g, "") : series[0].vals.replace(/\$/g, ""),
    // Excel names a chart with one series after it when the title is left automatic.
    title: typed || findAll(title, "v").map((v) => v.text).join("") || (title && series.length === 1 ? findAll(child(sers[0], "tx"), "v")[0]?.text ?? "" : ""),
    x: 0, y: 0, w: 480, h: 290,
    legend: !!child(chart, "legend"),
    seriesInColumns: firstRef.c1 === firstRef.c2,
    ...(stack === "stacked" || stack === "percentStacked" ? { stacked: true } : {}),
    ...(custom ? { colors: Array.from({ length: Math.max(colors.length, PALETTE.length) }, (_, i) => colors[i] ?? PALETTE[i % PALETTE.length]) } : {}),
  };
}

// ---------- positions ----------

const colSize = (sh: Sheet, c: number) => (sh.hiddenCols.has(c) ? 0 : sh.colWidths.get(c) ?? sh.defaultColWidth);
const rowSize = (sh: Sheet, r: number) => (sh.hiddenRows.has(r) ? 0 : sh.rowHeights.get(r) ?? sh.defaultRowHeight);

/** Position and size in pixels of something anchored to cells. */
export function placeChart(sh: Sheet, a: Anchor): { x: number; y: number; w: number; h: number } {
  const at = (m: Marker) => {
    let x = Math.min(m.colOff, colSize(sh, m.col)), y = Math.min(m.rowOff, rowSize(sh, m.row));
    for (let c = 0; c < m.col; c++) x += colSize(sh, c);
    for (let r = 0; r < m.row; r++) y += rowSize(sh, r);
    return { x, y };
  };
  const p = a.from ? at(a.from) : { x: a.x ?? 0, y: a.y ?? 0 };
  const q = a.to ? at(a.to) : { x: p.x + (a.w ?? 480), y: p.y + (a.h ?? 290) };
  return { x: Math.round(p.x), y: Math.round(p.y), w: Math.max(80, Math.round(q.x - p.x)), h: Math.max(60, Math.round(q.y - p.y)) };
}

function markerAt(sh: Sheet, x: number, y: number): Marker {
  let col = 0, row = 0;
  while (col < MAX_COLS - 1 && x >= colSize(sh, col)) x -= colSize(sh, col++);
  while (row < MAX_ROWS - 1 && y >= rowSize(sh, row)) y -= rowSize(sh, row++);
  return { col, colOff: Math.round(x * EMU), row, rowOff: Math.round(y * EMU) };
}

// ---------- write ----------

/** Adds the parts ExcelJS can't write to a workbook it has written. */
export async function addParts(wb: Workbook, data: ArrayBuffer): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);
  const types: string[] = [];
  let charts = 0;
  let drawings = 0;
  let spills = false;
  for (let i = 0; i < wb.sheets.length; i++) {
    const sh = wb.sheets[i];
    const path = `xl/worksheets/sheet${i + 1}.xml`;
    const xml = await readText(zip, path);
    if (!xml) continue;
    const split = /<\/sheetData>|<sheetData\s*\/>/.exec(xml)!;
    const cut = split.index + split[0].length;
    // Marks formulas that spill, so Excel shows them as =SORT(…) rather than {=SORT(…)}.
    const head = xml.slice(0, cut).replace(/<c (r="[A-Z]+\d+"[^>]*)>(?=<f t="array")/g, (_, a: string) => {
      spills = true;
      return `<c ${a} cm="1">`;
    });
    let tail = xml.slice(cut);
    /** Puts XML before the first of the elements that must come after it. */
    const insert = (part: string, before: string) => {
      const at = tail.search(new RegExp(`<(?:${before})[\\s/>]|</worksheet>`));
      tail = tail.slice(0, at) + part + tail.slice(at);
    };
    if (sh.validations.length) insert(validationXml(sh.validations), "hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|drawing|legacyDrawing|picture|tableParts|extLst");
    if (sh.charts.length) {
      drawings++;
      const rid = await addRel(zip, path, "drawing", `../drawings/drawingAsd${drawings}.xml`);
      insert(`<drawing xmlns:r="${REL}" r:id="${rid}"/>`, "legacyDrawing|legacyDrawingHF|picture|tableParts|extLst");
      const frames: string[] = [];
      const rels: string[] = [];
      sh.charts.forEach((c, n) => {
        charts++;
        zip.file(`xl/charts/chartAsd${charts}.xml`, chartXml(wb, sh, c));
        types.push(`<Override PartName="/xl/charts/chartAsd${charts}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
        rels.push(`<Relationship Id="rId${n + 1}" Type="${REL}/chart" Target="../charts/chartAsd${charts}.xml"/>`);
        const mark = (tag: string, m: Marker) => `<xdr:${tag}><xdr:col>${m.col}</xdr:col><xdr:colOff>${m.colOff}</xdr:colOff><xdr:row>${m.row}</xdr:row><xdr:rowOff>${m.rowOff}</xdr:rowOff></xdr:${tag}>`;
        frames.push(`<xdr:twoCellAnchor>${mark("from", markerAt(sh, c.x, c.y))}${mark("to", markerAt(sh, c.x + c.w, c.y + c.h))}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 2}" name="Chart ${n + 1}"${c.title ? ` descr="${esc(c.title)}"` : ""}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="rId${n + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`);
      });
      zip.file(`xl/drawings/drawingAsd${drawings}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${frames.join("")}</xdr:wsDr>`);
      zip.file(`xl/drawings/_rels/drawingAsd${drawings}.xml.rels`, relsXml(rels.join("")));
      types.push(`<Override PartName="/xl/drawings/drawingAsd${drawings}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
    }
    if (sh.sparklines.length) {
      const ext = sparklineXml(sh);
      if (tail.includes("<extLst>")) tail = tail.replace("<extLst>", `<extLst>${ext}`);
      else insert(`<extLst>${ext}</extLst>`, "$^");
    }
    zip.file(path, head + tail);
  }

  if (spills) {
    zip.file("xl/metadata.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="${MAIN}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`);
    types.push(`<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>`);
    await addRel(zip, "xl/workbook.xml", "sheetMetadata", "metadata.xml");
  }

  if (wb.names.size) {
    const names = [...wb.names].map(([name, def]) => `<definedName name="${esc(name)}">${esc(toExcel(def))}</definedName>`).join("");
    const book = (await readText(zip, "xl/workbook.xml"))!;
    zip.file("xl/workbook.xml", book.includes("<definedNames>") ? book.replace("<definedNames>", () => `<definedNames>${names}`) : book.replace("</sheets>", () => `</sheets><definedNames>${names}</definedNames>`));
  }
  if (types.length) {
    const ct = (await readText(zip, "[Content_Types].xml"))!;
    zip.file("[Content_Types].xml", ct.replace("</Types>", () => `${types.join("")}</Types>`));
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

const relsXml = (body: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${PKG_REL}">${body}</Relationships>`;

async function addRel(zip: JSZip, path: string, type: string, target: string): Promise<string> {
  const at = path.lastIndexOf("/");
  const file = `${path.slice(0, at)}/_rels/${path.slice(at + 1)}.rels`;
  const cur = (await readText(zip, file)) ?? relsXml("");
  const id = `rIdAsd${(cur.match(/<Relationship /g)?.length ?? 0) + 1}`;
  const rel = `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`;
  zip.file(file, /<\/Relationships>/.test(cur) ? cur.replace("</Relationships>", `${rel}</Relationships>`) : cur.replace(/<Relationships([^>]*)\/>/, `<Relationships$1>${rel}</Relationships>`));
  return id;
}

function validationXml(rules: Validation[]): string {
  const operand = (v: Validation, text: string | undefined): string => {
    if (text === undefined || text === "") return "";
    if (text.startsWith("=")) return esc(toExcel(text.slice(1)));
    if (v.type === "list") return esc(`"${text.split(",").map((t) => t.trim()).join(",").replace(/"/g, '""')}"`);
    const n = parseInput(text).value;
    return esc(typeof n === "number" ? String(n) : `"${text.replace(/"/g, '""')}"`);
  };
  const attr = (name: string, value: string | undefined) => (value ? ` ${name}="${esc(value)}"` : "");
  const items = rules.map((v) => {
    const two = v.type !== "list" && v.type !== "custom" && (v.op === "between" || v.op === "notBetween");
    return `<dataValidation type="${v.type}"${v.strict !== "stop" ? ` errorStyle="${v.strict}"` : ""}${v.type !== "list" && v.type !== "custom" ? ` operator="${v.op}"` : ""}${v.allowBlank ? ' allowBlank="1"' : ""} showInputMessage="1" showErrorMessage="1"${attr("errorTitle", v.errorTitle)}${attr("error", v.errorText)}${attr("promptTitle", v.promptTitle)}${attr("prompt", v.promptText)} sqref="${esc(v.range.replace(/\$/g, "").replace(/[ ,]+/g, " "))}"><formula1>${operand(v, v.a)}</formula1>${two ? `<formula2>${operand(v, v.b)}</formula2>` : ""}</dataValidation>`;
  });
  return `<dataValidations count="${items.length}">${items.join("")}</dataValidations>`;
}

function sparklineXml(sh: Sheet): string {
  const groups = new Map<string, Sparkline[]>();
  for (const s of sh.sparklines) {
    const k = `${s.type}|${s.color}`;
    groups.set(k, [...(groups.get(k) ?? []), s]);
  }
  const argb = (hex: string) => `FF${hex.slice(1).toUpperCase()}`;
  const xml = [...groups.values()].map((list) => {
    const { type, color } = list[0];
    const kind = type === "line" ? ' markers="0" last="1"' : ` type="${type === "winloss" ? "stacked" : "column"}" negative="1"`;
    return `<x14:sparklineGroup${kind} displayEmptyCellsAs="gap"><x14:colorSeries rgb="${argb(color)}"/><x14:colorNegative rgb="FFD13438"/><x14:colorLast rgb="${argb(color)}"/><x14:sparklines>${list.map((s) => `<x14:sparkline><xm:f>${esc(s.range.includes("!") ? s.range : `${quoteSheet(sh.name)}!${s.range}`)}</xm:f><xm:sqref>${s.cell}</xm:sqref></x14:sparkline>`).join("")}</x14:sparklines></x14:sparklineGroup>`;
  });
  return `<ext xmlns:x14="${X14}" uri="${SPARK_EXT}"><x14:sparklineGroups xmlns:xm="${XM}">${xml.join("")}</x14:sparklineGroups></ext>`;
}

// ---------- chart XML ----------

function chartXml(wb: Workbook, sh: Sheet, c: Chart): string {
  const series = chartSeries(wb, sh, c);
  const colors = c.colors?.length ? c.colors : PALETTE;
  const rgb = (i: number) => (colors[i % colors.length] ?? PALETTE[i % PALETTE.length]).slice(1).toUpperCase();
  const fill = (i: number) => `<a:solidFill><a:srgbClr val="${rgb(i)}"/></a:solidFill>`;
  const round = c.type === "pie" || c.type === "doughnut";

  const cells = (ref: CellsRef) => {
    const out: { v: ReturnType<Workbook["value"]>; fmt: string | undefined }[] = [];
    const { r1, c1, r2, c2 } = ref.range;
    for (let r = r1; r <= r2; r++) for (let col = c1; col <= c2; col++) out.push({ v: wb.value(ref.sheet, r, col), fmt: wb.numFmt(ref.sheet, r, col) });
    return out;
  };
  const textRef = (ref: CellsRef) => {
    const list = cells(ref);
    return `<c:strRef><c:f>${esc(absRef(ref))}</c:f><c:strCache><c:ptCount val="${list.length}"/>${list.map((x, i) => (x.v === null ? "" : `<c:pt idx="${i}"><c:v>${esc(formatValue(x.v, x.fmt).text)}</c:v></c:pt>`)).join("")}</c:strCache></c:strRef>`;
  };
  const numRef = (ref: CellsRef) => {
    const list = cells(ref);
    return `<c:numRef><c:f>${esc(absRef(ref))}</c:f><c:numCache><c:formatCode>${esc(list[0]?.fmt ?? "General")}</c:formatCode><c:ptCount val="${list.length}"/>${list.map((x, i) => (typeof x.v === "number" ? `<c:pt idx="${i}"><c:v>${x.v}</c:v></c:pt>` : "")).join("")}</c:numCache></c:numRef>`;
  };
  const ser = (s: SeriesRef, i: number) => {
    const name = s.nameRef ? `<c:tx>${textRef(s.nameRef)}</c:tx>` : s.name ? `<c:tx><c:v>${esc(s.name)}</c:v></c:tx>` : "";
    const head = `<c:idx val="${i}"/><c:order val="${i}"/>${name}`;
    const catTag = c.type === "scatter" ? "xVal" : "cat";
    const cats = s.cats ? `<c:${catTag}>${c.type === "scatter" ? numRef(s.cats) : textRef(s.cats)}</c:${catTag}>` : "";
    const vals = c.type === "scatter" ? `<c:yVal>${numRef(s.vals)}</c:yVal>` : `<c:val>${numRef(s.vals)}</c:val>`;
    let look = "";
    let end = "";
    if (round) {
      const n = cells(s.vals).length;
      look = Array.from({ length: n }, (_, p) => `<c:dPt><c:idx val="${p}"/><c:bubble3D val="0"/><c:spPr>${fill(p)}<a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>`).join("") +
        `<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="0"/></c:dLbls>`;
    } else if (c.type === "line") {
      look = `<c:spPr><a:ln w="28575" cap="rnd">${fill(i)}<a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${fill(i)}</c:spPr></c:marker>`;
      end = `<c:smooth val="0"/>`;
    } else if (c.type === "scatter") {
      look = `<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>${fill(i)}</c:spPr></c:marker>`;
      end = `<c:smooth val="0"/>`;
    } else look = `<c:spPr>${fill(i)}</c:spPr>${c.type === "area" ? "" : `<c:invertIfNegative val="0"/>`}`;
    return `<c:ser>${head}${look}${cats}${vals}${end}</c:ser>`;
  };
  // Excel's pie draws one series only.
  const sers = (c.type === "pie" ? series.slice(0, 1) : series).map(ser).join("");
  const axIds = `<c:axId val="111111111"/><c:axId val="222222222"/>`;
  const group = `<c:grouping val="${c.stacked ? "stacked" : c.type === "line" || c.type === "area" ? "standard" : "clustered"}"/><c:varyColors val="0"/>`;
  const plot = {
    column: () => `<c:barChart><c:barDir val="col"/>${group}${sers}<c:gapWidth val="60"/>${c.stacked ? '<c:overlap val="100"/>' : ""}${axIds}</c:barChart>`,
    bar: () => `<c:barChart><c:barDir val="bar"/>${group}${sers}<c:gapWidth val="60"/>${c.stacked ? '<c:overlap val="100"/>' : ""}${axIds}</c:barChart>`,
    // Lines aren't stacked in the app, so they aren't here either.
    line: () => `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}<c:marker val="1"/>${axIds}</c:lineChart>`,
    area: () => `<c:areaChart>${group}${sers}${axIds}</c:areaChart>`,
    pie: () => `<c:pieChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/></c:pieChart>`,
    doughnut: () => `<c:doughnutChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/><c:holeSize val="55"/></c:doughnutChart>`,
    scatter: () => `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers}${axIds}</c:scatterChart>`,
  }[c.type]();
  const grid = `<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>`;
  const across = c.type === "bar";
  const axis = (tag: string, id: string, cross: string, pos: string, lines: boolean, extra: string) =>
    `<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="${across && tag === "catAx" ? "maxMin" : "minMax"}"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${lines ? grid : ""}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="${across && tag === "valAx" ? "nextTo" : "low"}"/><c:crossAx val="${cross}"/><c:crosses val="${across && tag === "valAx" ? "max" : "autoZero"}"/>${extra}</c:${tag}>`;
  const axes = round ? "" : c.type === "scatter"
    ? axis("valAx", "111111111", "222222222", "b", false, `<c:crossBetween val="midCat"/>`) + axis("valAx", "222222222", "111111111", "l", true, `<c:crossBetween val="midCat"/>`)
    : axis("catAx", "111111111", "222222222", across ? "l" : "b", false, `<c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>`) +
      axis("valAx", "222222222", "111111111", across ? "b" : "l", true, `<c:crossBetween val="between"/>`);
  const title = c.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="0"/></a:pPr><a:r><a:rPr lang="en-GB" sz="1400" b="0"/><a:t>${esc(c.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : `<c:autoTitleDeleted val="1"/>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><c:roundedCorners val="0"/><c:chart>${title}<c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${c.legend ? `<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>` : ""}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}
