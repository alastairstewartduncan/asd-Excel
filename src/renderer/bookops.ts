// Opening, saving, exporting, printing, sheets, autosave, recovery and version history.
import type { BookFormat, PdfRequest, SaveFormat } from "../shared/types";
import { key, unkey } from "./engine/address";
import { Workbook, newSheet, type Sheet } from "./engine/workbook";
import { readXlsx, writeXlsx } from "./io/xlsx";
import { convertFromXlsx, convertToXlsx, isNativeXlsx } from "./io/convert";
import { SAVE_FORMATS, formatInfo, saveExt } from "../shared/formats";
import { fillSheetFromText, printRange, readDelimited, sheetToHtml, sniffDelimiter, writeDelimited } from "./io/text";
import { S, docKey } from "./state";
import { alertBox, confirmBox, h, openDialog, prompt, toast } from "./ui/dom";
import { scrollToTop } from "./grid/grid";
import { cancelEdit, isEditing, commitEdit } from "./grid/editor";

// ---------- dirty state ----------

export function markDirty(dirty = true) {
  S.dirty = dirty;
  window.api.setDirty(dirty, S.file.name);
  S.refresh();
}

/** Returns false if the user cancelled. */
export async function confirmLoseChanges(): Promise<boolean> {
  if (!S.dirty) return true;
  const choice = await window.api.confirmDiscard();
  if (choice === "cancel") return false;
  if (choice === "save") return saveWorkbook();
  return true;
}

function defaults() {
  return { font: S.settings.defaultFont, size: S.settings.defaultFontSize };
}

/** Makes a workbook the current one. */
export function loadWorkbook(wb: Workbook, file: typeof S.file) {
  if (isEditing()) cancelEdit();
  wireWorkbook(wb);
  S.wb = wb;
  S.file = file;
  S.clip = null;
  S.sel = { active: { row: 0, col: 0 }, ranges: [{ r1: 0, c1: 0, r2: 0, c2: 0 }] };
  scrollToTop();
  markDirty(false);
  S.refresh();
}

/** Connects workbook change events to the UI. */
export function wireWorkbook(wb: Workbook) {
  wb.onChange = () => {
    import("./features/condformat").then((m) => m.resetCondCache());
    markDirty(true);
    scheduleBackgroundSaves();
  };
  wb.getSelection = () => JSON.parse(JSON.stringify(S.sel));
  wb.onRestoreSelection = (sel) => {
    S.sel = sel as typeof S.sel;
  };
}

export function blankWorkbook(): Workbook {
  const wb = new Workbook({ defaultFont: S.settings.defaultFont, defaultFontSize: S.settings.defaultFontSize });
  wb.transact("New", () => wb.addSheet("Sheet1", 0, S.settings.defaultPage));
  wb.clearHistory();
  return wb;
}

export async function newWorkbook(template?: { name: string; build: (wb: Workbook) => void }) {
  if (!(await confirmLoseChanges())) return;
  const wb = blankWorkbook();
  if (template) {
    wb.transact("Template", () => template.build(wb));
    wb.clearHistory();
    wb.active = 0;
  }
  const name = `Book${++S.untitledCounter}`;
  loadWorkbook(wb, { path: null, name: template ? `${template.name}` : name, format: "xlsx" });
}

export async function openWorkbook(path?: string) {
  if (!(await confirmLoseChanges())) return;
  try {
    const f = await window.api.openFile(path);
    if (!f) return;
    const wb = await parseFile(f.format, f.data, f.name);
    const info = formatInfo(f.format);
    if (f.format === "xltx") {
      // Like Excel, a template opens as a new untitled workbook.
      loadWorkbook(wb, { path: null, name: f.name.replace(/\.[^.]+$/, ""), format: "xlsx" });
      toast(`New workbook from the ${f.name} template`);
      return;
    }
    // The app writes ordinary workbooks, which Excel refuses to open under a macro workbook's name.
    const macro = /\.xlsm$/i.test(f.name);
    const lost = wb.lost.length ? wb.lost : undefined;
    loadWorkbook(wb, { path: info.canSave && !macro ? f.path : null, name: f.name, format: f.format, lost });
    if (f.path) window.api.addRecent(f.path);
    if (f.format === "csv" || f.format === "tsv") toast(`Opened ${f.name}. Save as Excel (.xlsx) to keep formatting and formulas.`, 4000);
    else if (lost) toast(`${f.name} has things this app can't keep: ${lostWords(lost)}. Your file won't be changed unless you say so.`, 7000);
    else if (!info.keepsEverything) toast(`Opened ${f.name} (${info.label}). Save as Excel (.xlsx) to keep any formatting you add.`, 4500);
  } catch (err) {
    alertBox("Couldn't open the file", cleanError(err));
  }
}

const lostWords = (lost: string[]) => lost.map((t) => t.replace(/ \(.*\)$/, "").toLowerCase()).join(", ");

async function parseFile(format: BookFormat, data: string, name: string): Promise<Workbook> {
  if (format === "csv" || format === "tsv") {
    const delim = format === "tsv" && !/\.txt$/i.test(name) ? "\t" : undefined;
    return readDelimited(data, name, delim, S.settings.currencySymbol, defaults());
  }
  if (isNativeXlsx(format)) {
    const bytes = Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
    try {
      return await readXlsx(bytes.buffer, defaults());
    } catch (err) {
      // A zip that isn't really .xlsx (e.g. an .ods without its extension): let SheetJS try.
      try {
        return await readXlsx(await convertToXlsx(data), defaults());
      } catch {
        throw err;
      }
    }
  }
  return readXlsx(await convertToXlsx(data), defaults());
}

/** Data → Import: adds the sheets of another file to this workbook. */
export async function importIntoSheet() {
  try {
    const f = await window.api.openFile();
    if (!f) return;
    if (f.format !== "csv" && f.format !== "tsv") {
      const other = await parseFile(f.format, f.data, f.name);
      S.wb.transact("Import", () => {
        for (const sh of other.sheets) {
          let name = sh.name;
          let n = 2;
          while (S.wb.sheetByName(name)) name = `${sh.name} (${n++})`;
          sh.name = name;
          S.wb.sheets.push(sh);
        }
        S.wb.active = S.wb.sheets.length - other.sheets.length;
      });
    } else {
      S.wb.transact("Import", () => {
        let name = f.name.replace(/\.[^.]+$/, "").slice(0, 31) || "Data";
        let n = 2;
        const base = name;
        while (S.wb.sheetByName(name)) name = `${base} (${n++})`;
        const sh = S.wb.addSheet(name);
        fillSheetFromText(S.wb, sh, f.data, f.format === "tsv" && !/\.txt$/i.test(f.name) ? "\t" : sniffDelimiter(f.data), S.settings.currencySymbol);
        S.wb.active = S.wb.sheets.indexOf(sh);
      });
    }
    S.sel = { active: { row: 0, col: 0 }, ranges: [{ r1: 0, c1: 0, r2: 0, c2: 0 }] };
    scrollToTop();
    toast(`Imported ${f.name}`);
  } catch (err) {
    alertBox("Couldn't import the file", cleanError(err));
  }
}

function cleanError(err: unknown) {
  return (err instanceof Error ? err.message : String(err)).replace(/^Error invoking remote method '[^']+': (\w*Error: )?/, "");
}

// ---------- save / export ----------

function bytesToB64(bytes: Uint8Array): string {
  let s = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) s += String.fromCharCode(...bytes.subarray(i, i + chunk));
  return btoa(s);
}

export async function serialise(format: SaveFormat, wb: Workbook = S.wb): Promise<{ data: string; encoding: "base64" | "utf8" }> {
  switch (format) {
    case "xlsx":
      return { data: bytesToB64(await writeXlsx(wb)), encoding: "base64" };
    case "csv":
      return { data: writeDelimited(wb, wb.sheet, ","), encoding: "utf8" };
    case "tsv":
      return { data: writeDelimited(wb, wb.sheet, "\t"), encoding: "utf8" };
    case "html":
      return { data: sheetToHtml(wb, wb.sheet, { page: true, gridlines: true, title: S.file.name }), encoding: "utf8" };
    default:
      // Other workbook formats are converted from the app's own .xlsx.
      return convertFromXlsx(await writeXlsx(wb), format);
  }
}

/** What a format without formatting does keep. */
const keeps = (f: SaveFormat) => (formatInfo(f).keepsFormulas ? "values and formulas" : "values (formulas as their results)");

const isSaveFormat = (f: string): f is SaveFormat => (SAVE_FORMATS as string[]).includes(f);

/** Asks where to save, Excel (.xlsx) first unless another format is asked for. */
async function askWhere(format: SaveFormat, formats: SaveFormat[] = SAVE_FORMATS.filter((f) => f !== "html"), copy = false) {
  const base = (S.file.name.replace(/\.[^.]+$/, "") || "Book1") + (copy ? " (copy)" : "");
  return window.api.pickSavePath({ suggestedName: `${base}.${saveExt(format)}`, format, formats });
}

export async function saveWorkbook(saveAs = false, format?: SaveFormat): Promise<boolean> {
  if (isEditing() && !commitEdit(0, 0)) return false;
  const current = S.file.format;
  // Save keeps the file's own format when the app can write it; new files and Save As default to Excel.
  let target: SaveFormat = format ?? (!saveAs && S.file.path && isSaveFormat(current) && current !== "html" ? current : "xlsx");
  let path: string | null = saveAs || !S.file.path || target !== current ? null : S.file.path;
  if (path && (target === "csv" || target === "tsv") && S.wb.sheets.length > 1 && !S.file.keepFormat) {
    const ok = await confirmBox("Save as CSV", `CSV keeps only the current sheet (${S.wb.sheet.name}) and no formatting. Save it anyway? Choose File ▸ Save As ▸ Excel to keep everything.`, "Save CSV");
    if (!ok) return false;
    S.file.keepFormat = true;
  } else if (path && !formatInfo(target).keepsEverything && !S.file.keepFormat) {
    const info = formatInfo(target);
    const d = openDialog("Keep this format?", h("p", {}, `${S.file.name} is in ${info.label} format. Saving in it keeps ${keeps(target)}, but not fonts, colours, borders, charts or notes. Save an Excel workbook (.xlsx) instead to keep everything.`), [
      { label: "Cancel", value: "cancel" },
      { label: `Keep .${saveExt(target)}`, value: "keep" },
      { label: "Save as Excel (.xlsx)", value: "xlsx", primary: true },
    ], { width: 480 });
    const choice = await d.result;
    if (choice === "cancel") return false;
    if (choice === "xlsx") {
      target = "xlsx";
      path = null;
    } else S.file.keepFormat = true;
  }
  if (path && S.file.lost?.length) {
    const d = openDialog("Save over the original?", [
      h("p", {}, `${S.file.name} has things that A.S.D Excel can't keep. Saving over it removes them:`),
      h("ul", { class: "lost-list" }, ...S.file.lost.map((t) => h("li", {}, t))),
      h("p", {}, "Save a copy to leave the original as it is."),
    ], [
      { label: "Cancel", value: "cancel" },
      { label: "Save over it", value: "over" },
      { label: "Save a copy", value: "copy", primary: true },
    ], { width: 480 });
    const choice = await d.result;
    if (choice !== "over" && choice !== "copy") return false;
    if (choice === "over") S.file.lost = undefined;
    else path = null;
  }
  try {
    if (!path) {
      const picked = await askWhere(target, undefined, !!S.file.lost?.length);
      if (!picked) return false;
      path = picked.path;
      target = picked.format;
    }
    const { data, encoding } = await serialise(target);
    const res = await window.api.saveFile({ path, suggestedName: S.file.name, format: target, data, encoding });
    if (!res) return false;
    const keep = res.path === S.file.path && res.format === S.file.format ? S.file.keepFormat : undefined;
    S.file = { path: res.path, name: res.name, format: res.format, keepFormat: keep };
    markDirty(false);
    window.api.addRecent(res.path);
    window.api.addVersion(docKey(), snapshot());
    window.api.writeRecovery(null);
    toast(`Saved ${res.name}`);
    if (res.format === "csv" || res.format === "tsv") toast("Saved as text: only the current sheet's values are kept in this format.", 4500);
    else if (!formatInfo(res.format).keepsEverything) toast(`Saved as ${formatInfo(res.format).label}: ${keeps(res.format)} kept, formatting isn't.`, 4500);
    return true;
  } catch (err) {
    alertBox("Couldn't save", cleanError(err));
    return false;
  }
}

export async function exportAs(format: SaveFormat) {
  try {
    const base = S.file.name.replace(/\.[^.]+$/, "");
    const wholeBook = !["csv", "tsv", "html"].includes(format) || S.wb.sheets.length === 1;
    const suggestedName = `${wholeBook ? base : `${base} - ${S.wb.sheet.name}`}.${saveExt(format)}`;
    const picked = await window.api.pickSavePath({ suggestedName, format, formats: [format] });
    if (!picked) return;
    const { data, encoding } = await serialise(picked.format);
    const res = await window.api.saveFile({ path: picked.path, suggestedName, format: picked.format, data, encoding });
    if (res) toast(`Exported ${res.name}`);
  } catch (err) {
    alertBox("Couldn't export", cleanError(err));
  }
}

/** Android: sends a copy of the workbook (or the sheet, for text formats) to another app. */
export async function shareCopy(format: SaveFormat = "xlsx") {
  if (!window.api.shareFile) return;
  if (isEditing() && !commitEdit(0, 0)) return;
  try {
    const { data, encoding } = await serialise(format);
    const base = S.file.name.replace(/\.[^.]+$/, "") || "Book1";
    await window.api.shareFile(`${base}.${saveExt(format)}`, data, encoding);
  } catch (err) {
    if (/cancel/i.test(String(err))) return;
    alertBox("Couldn't share", cleanError(err));
  }
}

// ---------- printing & PDF ----------

const PAPER_MM: Record<string, [number, number]> = { A4: [210, 297], A3: [297, 420], A5: [148, 210], Letter: [215.9, 279.4], Legal: [215.9, 355.6] };

/** Lays the active sheet out for printing in #print-root. */
function buildPrintLayout(sheets: Sheet[] = [S.wb.sheet]) {
  let root = document.getElementById("print-root");
  if (!root) {
    root = h("div", { id: "print-root" });
    document.body.append(root);
  }
  root.innerHTML = "";
  const p = sheets[0].print;
  const [wMm, hMm] = PAPER_MM[p.size] ?? PAPER_MM.A4;
  const pageW = ((p.orientation === "landscape" ? hMm : wMm) - p.margins.left - p.margins.right) * (96 / 25.4);
  sheets.forEach((sh, i) => {
    const r = printRange(S.wb, sh);
    const block = h("div", { class: "print-sheet" + (i ? " page-break" : "") });
    if (sh.print.header) block.append(h("div", { class: "print-header" }, sh.print.header.replace(/\{SHEET\}/g, sh.name).replace(/\{FILE\}/g, S.file.name).replace(/\{DATE\}/g, new Date().toLocaleDateString("en-GB")).replace(/\{PAGE\}|\{PAGES\}/g, "")));
    if (!r && !sh.charts.length) {
      block.append(h("p", { class: "muted" }, `${sh.name} is empty.`));
    } else if (r) {
      const wrap = h("div", { class: "print-table" });
      wrap.innerHTML = sheetToHtml(S.wb, sh, { range: r, gridlines: sh.print.gridlines, headings: sh.print.headings });
      block.append(wrap);
      if (sh.print.fitWidth) {
        let tableW = sh.print.headings ? 36 : 0;
        for (let c = r.c1; c <= r.c2; c++) if (!sh.hiddenCols.has(c)) tableW += sh.colWidths.get(c) ?? sh.defaultColWidth;
        if (tableW > pageW) (wrap.style as unknown as { zoom: string }).zoom = String(pageW / tableW);
      }
    }
    if (sh.charts.length) {
      const charts = h("div", { class: "print-charts" });
      import("./features/charts").then((m) => sh.charts.forEach((c) => charts.append(m.chartSvgElement(sh, c))));
      block.append(charts);
    }
    root!.append(block);
  });
  let style = document.getElementById("page-css") as HTMLStyleElement | null;
  if (!style) {
    style = document.createElement("style");
    style.id = "page-css";
    document.head.append(style);
  }
  style.textContent = `@page { size: ${p.size} ${p.orientation}; margin: ${p.margins.top}mm ${p.margins.right}mm ${p.margins.bottom}mm ${p.margins.left}mm; }`;
}

function pdfRequest(): PdfRequest {
  const p = S.wb.sheet.print;
  return { suggestedName: S.file.name, page: { size: p.size, orientation: p.orientation, margins: p.margins }, title: S.file.name, pageNumbers: /\{PAGE\}/.test(p.footer) };
}

async function withPrintLayout<T>(fn: () => Promise<T>, all = false): Promise<T> {
  if (isEditing()) commitEdit(0, 0);
  buildPrintLayout(all ? S.wb.sheets.filter((s) => !s.hidden) : [S.wb.sheet]);
  // Let charts render.
  await new Promise((r) => setTimeout(r, 60));
  document.body.classList.add("printing");
  try {
    return await fn();
  } finally {
    document.body.classList.remove("printing");
  }
}

export async function exportPdf(all = false) {
  const path = await withPrintLayout(() => window.api.exportPdf(pdfRequest()), all);
  if (path) toast("PDF exported");
}

export async function printPreviewUrl(all = false): Promise<string> {
  const b64 = await withPrintLayout(() => window.api.printPreview(pdfRequest()), all);
  const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
  return URL.createObjectURL(new Blob([bytes], { type: "application/pdf" }));
}

export interface PrintOptions {
  deviceName?: string;
  copies?: number;
  showDialog?: boolean;
  pages?: string;
  all?: boolean;
}

export function parsePageRanges(text: string | undefined): { from: number; to: number }[] | null {
  if (!text || !text.trim()) return [];
  const out: { from: number; to: number }[] = [];
  for (const part of text.split(",")) {
    const m = part.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/);
    if (!m) return null;
    const a = +m[1], b = m[2] ? +m[2] : a;
    if (a < 1 || b < a) return null;
    out.push({ from: a - 1, to: b - 1 });
  }
  return out;
}

export async function printWorkbook(opts: PrintOptions = {}) {
  const ranges = parsePageRanges(opts.pages);
  if (ranges === null) {
    alertBox("Print", "Type pages like 1-3, 5 or leave the box empty to print every page.");
    return false;
  }
  const p = S.wb.sheet.print;
  const res = await withPrintLayout(() =>
    window.api.print({ page: { size: p.size, orientation: p.orientation, margins: p.margins }, deviceName: opts.deviceName, copies: opts.copies, showDialog: opts.showDialog, pageRanges: ranges }), opts.all);
  if (res.ok) {
    // On Android the phone's print screen is now open and reports for itself.
    if (window.api.platform !== "android") toast(opts.deviceName && !opts.showDialog ? `Sent to ${opts.deviceName}` : "Sent to printer");
    return true;
  }
  if (/cancel/i.test(res.reason)) return false;
  const d = openDialog("Printing didn't work", h("p", {}, `Windows reported: ${res.reason}. You can open the sheet as a PDF instead and print it from there.`),
    [{ label: "Close", value: "close" }, { label: "Open as PDF to print", value: "pdf", primary: true }], { width: 460 });
  if ((await d.result) === "pdf") await printViaPdf(opts.all);
  return false;
}

export async function printViaPdf(all = false) {
  try {
    await withPrintLayout(() => window.api.printViaPdf(pdfRequest()), all);
    toast("Opened in your PDF viewer. Press Ctrl+P there to print.", 4000);
  } catch (err) {
    alertBox("Couldn't open the PDF", cleanError(err));
  }
}

// ---------- sheets ----------

export function activateSheet(i: number) {
  if (isEditing() && !commitEdit(0, 0)) return;
  if (i === S.wb.active) return;
  saveSheetView();
  S.wb.active = i;
  restoreSheetView();
  S.refresh();
}

const sheetViews = new Map<string, { sel: typeof S.sel; scroll: [number, number] }>();
function saveSheetView() {
  const sc = document.querySelector(".grid-scroll") as HTMLElement | null;
  sheetViews.set(S.wb.sheet.id, { sel: JSON.parse(JSON.stringify(S.sel)), scroll: [sc?.scrollLeft ?? 0, sc?.scrollTop ?? 0] });
}
function restoreSheetView() {
  const v = sheetViews.get(S.wb.sheet.id);
  const sc = document.querySelector(".grid-scroll") as HTMLElement | null;
  S.sel = v?.sel ?? { active: { row: 0, col: 0 }, ranges: [{ r1: 0, c1: 0, r2: 0, c2: 0 }] };
  if (sc) {
    sc.scrollLeft = v?.scroll[0] ?? 0;
    sc.scrollTop = v?.scroll[1] ?? 0;
  }
}

export function insertSheet() {
  saveSheetView();
  S.wb.transact("Insert Sheet", () => {
    const sh = S.wb.addSheet(undefined, S.wb.active + 1, S.settings.defaultPage);
    S.wb.active = S.wb.sheets.indexOf(sh);
  });
  restoreSheetView();
}

export async function deleteSheet(i: number) {
  if (S.wb.sheets.filter((s) => !s.hidden).length <= 1 && !S.wb.sheets[i].hidden) return toast("A workbook needs at least one sheet.");
  const sh = S.wb.sheets[i];
  const empty = !sh.cells.size && !sh.charts.length;
  if (!empty && !(await confirmBox("Delete sheet", `Delete "${sh.name}"? You can undo this with Ctrl+Z.`, "Delete"))) return;
  S.wb.transact("Delete Sheet", () => S.wb.deleteSheet(i));
  restoreSheetView();
}

export function validSheetName(name: string, except?: Sheet): string | null {
  const n = name.trim();
  if (!n) return "Type a name for the sheet.";
  if (n.length > 31) return "Sheet names can be up to 31 characters.";
  if (/[\\/?*[\]:]/.test(n)) return "Sheet names can't contain \\ / ? * [ ] or :";
  if (/^'|'$/.test(n)) return "Sheet names can't start or end with an apostrophe.";
  const other = S.wb.sheetByName(n);
  if (other && other !== except) return "That name is already taken. Try a different one.";
  return null;
}

export async function renameSheetPrompt(i: number) {
  const sh = S.wb.sheets[i];
  const name = await prompt("Rename sheet", "Sheet name", sh.name);
  if (name === null || name === sh.name) return;
  const problem = validSheetName(name, sh);
  if (problem) return alertBox("Rename sheet", problem);
  S.wb.transact("Rename Sheet", () => S.wb.renameSheet(sh, name.trim()));
}

export function renameSheet(i: number, name: string): boolean {
  const sh = S.wb.sheets[i];
  if (name === sh.name) return true;
  const problem = validSheetName(name, sh);
  if (problem) {
    alertBox("Rename sheet", problem);
    return false;
  }
  S.wb.transact("Rename Sheet", () => S.wb.renameSheet(sh, name.trim()));
  return true;
}

export function duplicateSheet(i: number) {
  saveSheetView();
  S.wb.transact("Duplicate Sheet", () => {
    S.wb.duplicateSheet(i);
    S.wb.active = i + 1;
  });
  restoreSheetView();
}

export function moveSheet(from: number, to: number) {
  if (from === to || to < 0 || to >= S.wb.sheets.length) return;
  S.wb.transact("Move Sheet", () => S.wb.moveSheet(from, to));
}

/** The next sheet along that isn't hidden, going round at the ends. */
export function nextSheet(from: number, dir: number): number {
  const n = S.wb.sheets.length;
  let i = from;
  do i = (i + dir + n) % n;
  while (S.wb.sheets[i].hidden && i !== from);
  return i;
}

export function hideSheet(i: number) {
  if (S.wb.sheets.filter((s) => !s.hidden).length <= 1) return toast("A workbook needs at least one sheet showing.");
  saveSheetView();
  S.wb.transact("Hide Sheet", () => {
    S.wb.sheets[i].hidden = "hidden";
    S.wb.showActive();
  });
  restoreSheetView();
}

export async function unhideSheets() {
  const hidden = S.wb.sheets.filter((s) => s.hidden === "hidden");
  if (!hidden.length) return toast("No sheets are hidden.");
  const boxes = hidden.map((s) => ({ s, box: h("input", { type: "checkbox", checked: hidden.length === 1 }) as HTMLInputElement }));
  const d = openDialog("Unhide sheets", h("div", { class: "unhide-list" }, ...boxes.map((b) => h("label", { class: "check" }, b.box, ` ${b.s.name}`))),
    [{ label: "Cancel", value: "cancel" }, { label: "Unhide", value: "ok", primary: true }], { width: 340 });
  if ((await d.result) !== "ok") return;
  const ids = boxes.filter((b) => b.box.checked).map((b) => b.s.id);
  if (!ids.length) return;
  saveSheetView();
  S.wb.transact("Unhide Sheets", () => {
    for (const s of S.wb.sheets) if (ids.includes(s.id)) s.hidden = undefined;
    S.wb.active = S.wb.sheets.findIndex((s) => s.id === ids[0]);
  });
  restoreSheetView();
}

export function setTabColor(i: number, color: string | undefined) {
  S.wb.transact("Tab Colour", () => {
    S.wb.sheets[i].tabColor = color;
  });
}

// ---------- autosave, recovery, versions ----------

interface SheetJson extends Omit<Sheet, "cells" | "colWidths" | "rowHeights" | "hiddenRows" | "hiddenCols"> {
  cells: [number, unknown][];
  colWidths: [number, number][];
  rowHeights: [number, number][];
  hiddenRows: number[];
  hiddenCols: number[];
}

export function workbookToJson(wb: Workbook) {
  return {
    sheets: wb.sheets.map((s) => ({ ...s, cells: [...s.cells], colWidths: [...s.colWidths], rowHeights: [...s.rowHeights], hiddenRows: [...s.hiddenRows], hiddenCols: [...s.hiddenCols] })),
    names: [...wb.names],
    active: wb.active,
    opts: wb.opts,
  };
}

export function workbookFromJson(j: ReturnType<typeof workbookToJson>): Workbook {
  const wb = new Workbook(j.opts);
  wb.sheets = (j.sheets as unknown as SheetJson[]).map((s) => ({
    ...newSheet(s.name),
    ...s,
    cells: new Map(s.cells as [number, never][]),
    colWidths: new Map(s.colWidths),
    rowHeights: new Map(s.rowHeights),
    hiddenRows: new Set(s.hiddenRows),
    hiddenCols: new Set(s.hiddenCols),
  }));
  wb.names = new Map(j.names);
  wb.active = Math.min(j.active, wb.sheets.length - 1);
  return wb;
}

export function snapshot() {
  return JSON.stringify({ v: 1, book: workbookToJson(S.wb), file: S.file, savedAt: new Date().toISOString() });
}

export function restoreSnapshot(json: string, asCopy = false) {
  const snap = JSON.parse(json);
  const wb = workbookFromJson(snap.book);
  const file = asCopy ? { path: null, name: `${(snap.file?.name ?? "Recovered").replace(/\.[^.]+$/, "")} (recovered)`, format: "xlsx" as SaveFormat } : snap.file;
  loadWorkbook(wb, file);
  markDirty(true);
}

let recoveryTimer: number | undefined;
let autosaveTimer: number | undefined;

export function scheduleBackgroundSaves() {
  clearTimeout(recoveryTimer);
  recoveryTimer = window.setTimeout(() => {
    if (S.dirty) window.api.writeRecovery(snapshot());
  }, 3000);
  clearTimeout(autosaveTimer);
  if (S.settings.autosave && S.file.path && S.file.format === "xlsx" && !S.file.lost?.length) {
    autosaveTimer = window.setTimeout(async () => {
      if (!S.dirty || !S.file.path || S.file.lost?.length || isEditing()) return;
      const { data, encoding } = await serialise("xlsx");
      await window.api.saveFile({ path: S.file.path, format: "xlsx", data, encoding });
      markDirty(false);
      window.api.writeRecovery(null);
      const el = document.getElementById("autosave-state");
      if (el) el.textContent = "Saved";
    }, 30000);
  }
}

export async function checkRecovery() {
  const json = await window.api.readRecovery();
  if (!json) return;
  let snap: { file?: { name?: string }; savedAt?: string };
  try {
    snap = JSON.parse(json);
  } catch {
    window.api.writeRecovery(null);
    return;
  }
  const d = openDialog("Workbook Recovery", [
    h("p", {}, "A.S.D Excel closed before your work was saved. A recovered copy is available:"),
    h("p", {}, h("strong", {}, snap.file?.name ?? "Workbook"), ` — ${snap.savedAt ? new Date(snap.savedAt).toLocaleString("en-GB") : ""}`),
  ], [{ label: "Discard", value: "discard" }, { label: "Restore", value: "restore", primary: true }], { width: 440 });
  const v = await d.result;
  if (v === "restore") restoreSnapshot(json, true);
  if (v === "discard") window.api.writeRecovery(null);
}

export async function showVersionHistory() {
  const versions = await window.api.listVersions(docKey());
  const list = h("div", { class: "version-list" });
  if (!versions.length) list.append(h("p", { class: "muted" }, "No saved versions yet. A version is kept each time you save (up to 50)."));
  let d: ReturnType<typeof openDialog> | null = null;
  for (const v of versions) {
    list.append(h("div", { class: "version-row" },
      h("span", {}, new Date(v.date).toLocaleString("en-GB", { dateStyle: "medium", timeStyle: "short" })),
      h("span", { class: "muted" }, `${Math.max(1, Math.round(v.size / 1024))} KB`),
      h("button", { class: "btn", onclick: async () => {
        const json = await window.api.getVersion(docKey(), v.id);
        if (!json) return;
        d?.close();
        if (!(await confirmLoseChanges())) return;
        const snap = JSON.parse(json);
        loadWorkbook(workbookFromJson(snap.book), S.file);
        markDirty(true);
        toast("Version restored. Save to keep it.");
      } }, "Restore")));
  }
  d = openDialog(`Version History — ${S.file.name}`, list, undefined, { width: 480 });
}

void key;
void unkey;
