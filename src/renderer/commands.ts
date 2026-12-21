// Every action in the app, used by the ribbon, the keyboard shortcuts and the command palette.
import { MAX_COLS, MAX_ROWS, normRange, rangeAddr } from "./engine/address";
import { accountingFormat, currencyFormat, stepDecimals } from "./engine/format";
import { dateToSerial, nowSerial, todaySerial } from "./engine/values";
import { S, curRange } from "./state";
import * as ops from "./ops";
import * as book from "./bookops";
import * as dlg from "./dialogs";
import * as ai from "./panels/ai";
import { openList, validationDialog } from "./features/validation";
import { validationAt } from "./features/rules";
import { clearSparklines, sparklineDialog } from "./features/sparklines";
import { paneOpen } from "./panels/pane";
import { prompt, toast } from "./ui/dom";
import { redraw, scrollToCell } from "./grid/grid";
import { startEdit } from "./grid/editor";
import { selectAll } from "./grid/select";

export interface Command {
  id: string;
  label: string;
  icon?: string;
  group: string;
  shortcut?: string;
  run: (anchor?: HTMLElement) => unknown;
  active?: () => boolean;
  enabled?: () => boolean;
  /** Hidden from the command palette. */
  hidden?: boolean;
}

export const FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

const st = () => ops.activeStyle();
const sym = () => S.settings?.currencySymbol ?? "£";

function stepFont(dir: 1 | -1) {
  ops.applyStyle(dir > 0 ? "Increase Font Size" : "Decrease Font Size", (s) => {
    const cur = s.size ?? S.wb.opts.defaultFontSize;
    const next = dir > 0 ? FONT_SIZES.find((x) => x > cur) ?? cur + 2 : [...FONT_SIZES].reverse().find((x) => x < cur) ?? Math.max(1, cur - 1);
    return { ...s, size: next };
  });
}

function numFmt(fmt: string | undefined, label = "Number Format") {
  ops.setStyle({ numFmt: fmt }, label);
}

function stepDec(dir: 1 | -1) {
  const a = S.sel.active;
  const v = S.wb.value(S.wb.sheet, a.row, a.col);
  const next = stepDecimals(st().numFmt, dir, v);
  ops.applyStyle(dir > 0 ? "Increase Decimal" : "Decrease Decimal", (s) => ({ ...s, numFmt: next }));
}

function indent(dir: 1 | -1) {
  ops.applyStyle("Indent", (s) => {
    const n = Math.max(0, Math.min(15, (s.indent ?? 0) + dir));
    return { ...s, indent: n || undefined, align: n ? s.align ?? "left" : s.align };
  });
}

let painter: { style: ReturnType<typeof st> } | null = null;
function formatPainter() {
  if (painter) {
    painter = null;
    S.refresh();
    return;
  }
  painter = { style: { ...st() } };
  toast("Format Painter: select the cells to format.");
  const once = () => {
    window.removeEventListener("mouseup", once, true);
    setTimeout(() => {
      if (!painter) return;
      const p = painter;
      painter = null;
      ops.applyStyle("Format Painter", () => ({ ...p.style }));
    }, 0);
  };
  setTimeout(() => window.addEventListener("mouseup", once, true), 0);
  S.refresh();
}

export function setZoom(z: number) {
  S.zoom = Math.max(0.1, Math.min(4, Math.round(z * 100) / 100));
  S.refresh();
}

export function setDark(on: boolean) {
  S.settings.darkMode = on;
  window.api.setSettings({ darkMode: on });
  S.refresh();
}

function insertNow(kind: "date" | "time") {
  const { row, col } = S.sel.active;
  ops.tx(kind === "date" ? "Insert Date" : "Insert Time", () => {
    const v = kind === "date" ? todaySerial() : nowSerial() % 1;
    S.wb.setContent(S.wb.sheet, row, col, v, undefined, kind === "date" ? "dd/mm/yyyy" : "hh:mm");
  });
}

function selectWhole(axis: "row" | "col") {
  const r = normRange(curRange());
  S.sel.ranges[S.sel.ranges.length - 1] = axis === "col" ? { r1: 0, c1: r.c1, r2: MAX_ROWS - 1, c2: r.c2 } : { r1: r.r1, c1: 0, r2: r.r2, c2: MAX_COLS - 1 };
  S.refresh();
}

function switchSheet(dir: 1 | -1) {
  book.activateSheet(book.nextSheet(S.wb.active, dir));
}

const C: Command[] = [
  // File
  { id: "file.new", label: "New workbook", icon: "FilePlus", group: "File", shortcut: "Ctrl+N", run: () => book.newWorkbook() },
  { id: "file.open", label: "Open…", icon: "FolderOpen", group: "File", shortcut: "Ctrl+O", run: () => book.openWorkbook() },
  { id: "file.save", label: "Save", icon: "Save", group: "File", shortcut: "Ctrl+S", run: () => book.saveWorkbook() },
  { id: "file.saveAs", label: "Save As…", icon: "Save", group: "File", shortcut: "F12", run: () => book.saveWorkbook(true) },
  { id: "file.print", label: "Print…", icon: "Printer", group: "File", shortcut: "Ctrl+P", run: () => import("./ui/backstage").then((m) => m.openBackstage("print")) },
  { id: "file.pdf", label: "Export as PDF", icon: "FileDown", group: "File", run: () => book.exportPdf() },
  { id: "file.export.xlsx", label: "Export as Excel workbook (.xlsx)", icon: "FileSpreadsheet", group: "File", run: () => book.exportAs("xlsx") },
  { id: "file.export.csv", label: "Export sheet as CSV (.csv)", icon: "FileText", group: "File", run: () => book.exportAs("csv") },
  { id: "file.export.tsv", label: "Export sheet as tab-separated text", icon: "FileText", group: "File", run: () => book.exportAs("tsv") },
  { id: "file.export.ods", label: "Export as OpenDocument spreadsheet (.ods)", icon: "FileSpreadsheet", group: "File", run: () => book.exportAs("ods") },
  { id: "file.export.xls", label: "Export as Excel 97-2003 workbook (.xls)", icon: "FileSpreadsheet", group: "File", run: () => book.exportAs("xls") },
  { id: "file.export.xlsb", label: "Export as Excel binary workbook (.xlsb)", icon: "FileSpreadsheet", group: "File", run: () => book.exportAs("xlsb") },
  { id: "file.export.xltx", label: "Export as Excel template (.xltx)", icon: "LayoutTemplate", group: "File", run: () => book.exportAs("xltx") },
  { id: "file.export.fods", label: "Export as flat OpenDocument (.fods)", icon: "FileCode", group: "File", run: () => book.exportAs("fods") },
  { id: "file.export.html", label: "Export sheet as web page (.html)", icon: "Globe", group: "File", run: () => book.exportAs("html") },
  { id: "file.share", label: "Share a copy…", icon: "Share2", group: "File", run: () => book.shareCopy(), enabled: () => !!window.api.shareFile },
  { id: "file.importCsv", label: "Import CSV into a new sheet…", icon: "FileInput", group: "Data", run: () => book.importIntoSheet() },
  { id: "file.history", label: "Version history…", icon: "History", group: "File", run: () => book.showVersionHistory() },
  { id: "file.options", label: "Options…", icon: "Settings", group: "File", run: () => dlg.showOptions() },

  // Edit
  { id: "edit.undo", label: "Undo", icon: "Undo2", group: "Edit", shortcut: "Ctrl+Z", run: () => { S.wb.undo(); }, enabled: () => S.wb.canUndo() },
  { id: "edit.redo", label: "Redo", icon: "Redo2", group: "Edit", shortcut: "Ctrl+Y", run: () => { S.wb.redo(); }, enabled: () => S.wb.canRedo() },
  { id: "edit.cut", label: "Cut", icon: "Scissors", group: "Edit", shortcut: "Ctrl+X", run: () => ops.copySelection(true) },
  { id: "edit.copy", label: "Copy", icon: "Copy", group: "Edit", shortcut: "Ctrl+C", run: () => ops.copySelection(false) },
  { id: "edit.paste", label: "Paste", icon: "ClipboardPaste", group: "Edit", shortcut: "Ctrl+V", run: () => ops.paste("all") },
  { id: "edit.pasteValues", label: "Paste values", icon: "ClipboardType", group: "Edit", shortcut: "Ctrl+Shift+V", run: () => ops.paste("values") },
  { id: "edit.pasteFormulas", label: "Paste formulas", icon: "Sigma", group: "Edit", run: () => ops.paste("formulas") },
  { id: "edit.pasteFormats", label: "Paste formatting", icon: "Paintbrush", group: "Edit", run: () => ops.paste("formats") },
  { id: "edit.pasteTranspose", label: "Paste transposed", icon: "ArrowDownUp", group: "Edit", run: () => ops.paste("transpose") },
  { id: "edit.pasteNoBorders", label: "Paste without borders", icon: "Square", group: "Edit", run: () => ops.paste("noBorders") },
  { id: "edit.pasteWidths", label: "Paste column widths", icon: "MoveHorizontal", group: "Edit", run: () => ops.paste("widths") },
  { id: "edit.pasteSpecial", label: "Paste special…", icon: "ClipboardList", group: "Edit", shortcut: "Ctrl+Alt+V", run: (a) => dlg.pasteSpecialMenu(a) },
  { id: "edit.painter", label: "Format Painter", icon: "Paintbrush", group: "Edit", run: () => formatPainter(), active: () => !!painter },
  { id: "edit.find", label: "Find…", icon: "Search", group: "Edit", shortcut: "Ctrl+F", run: () => dlg.showFindReplace(false) },
  { id: "edit.replace", label: "Replace…", icon: "Replace", group: "Edit", shortcut: "Ctrl+H", run: () => dlg.showFindReplace(true) },
  { id: "edit.goto", label: "Go To…", icon: "LocateFixed", group: "Edit", shortcut: "Ctrl+G", run: () => dlg.showGoTo() },
  { id: "edit.selectAll", label: "Select all", icon: "SquareDashed", group: "Edit", shortcut: "Ctrl+A", run: () => selectAll() },
  { id: "edit.edit", label: "Edit cell", icon: "PencilLine", group: "Edit", shortcut: "F2", run: () => startEdit(undefined, "edit") },
  { id: "edit.clearContents", label: "Clear contents", icon: "Eraser", group: "Edit", shortcut: "Delete", run: () => ops.clear("contents") },
  { id: "edit.clearFormats", label: "Clear formats", icon: "RemoveFormatting", group: "Edit", run: () => ops.clear("formats") },
  { id: "edit.clearAll", label: "Clear all", icon: "Trash2", group: "Edit", run: () => ops.clear("all") },
  { id: "edit.clearNotes", label: "Clear notes", icon: "MessageSquareX", group: "Edit", run: () => ops.clear("notes") },
  { id: "edit.clearLinks", label: "Clear hyperlinks", icon: "Unlink", group: "Edit", run: () => ops.clear("links") },
  { id: "edit.fillDown", label: "Fill down", icon: "ArrowDownToLine", group: "Edit", shortcut: "Ctrl+D", run: () => ops.fillDownRight("down") },
  { id: "edit.fillRight", label: "Fill right", icon: "ArrowRightToLine", group: "Edit", shortcut: "Ctrl+R", run: () => ops.fillDownRight("right") },
  { id: "edit.series", label: "Fill series…", icon: "ListOrdered", group: "Edit", run: () => dlg.showSeries() },

  // Font
  { id: "fmt.bold", label: "Bold", icon: "Bold", group: "Format", shortcut: "Ctrl+B", run: () => ops.toggleStyle("bold"), active: () => !!st().bold },
  { id: "fmt.italic", label: "Italic", icon: "Italic", group: "Format", shortcut: "Ctrl+I", run: () => ops.toggleStyle("italic"), active: () => !!st().italic },
  { id: "fmt.underline", label: "Underline", icon: "Underline", group: "Format", shortcut: "Ctrl+U", run: () => ops.toggleStyle("underline"), active: () => !!st().underline },
  { id: "fmt.strike", label: "Strikethrough", icon: "Strikethrough", group: "Format", shortcut: "Ctrl+5", run: () => ops.toggleStyle("strike"), active: () => !!st().strike },
  { id: "fmt.grow", label: "Increase font size", icon: "AArrowUp", group: "Format", run: () => stepFont(1) },
  { id: "fmt.shrink", label: "Decrease font size", icon: "AArrowDown", group: "Format", run: () => stepFont(-1) },
  { id: "fmt.cells", label: "Format Cells…", icon: "SlidersHorizontal", group: "Format", shortcut: "Ctrl+1", run: () => dlg.showFormatCells() },
  { id: "fmt.clear", label: "Clear formats", icon: "RemoveFormatting", group: "Format", run: () => ops.clear("formats") },
  { id: "fmt.table", label: "Format as Table", icon: "Table", group: "Format", run: (a) => dlg.formatAsTableMenu(a) },
  { id: "fmt.cellStyles", label: "Cell Styles", icon: "Palette", group: "Format", run: (a) => dlg.cellStylesMenu(a) },

  // Alignment
  { id: "align.left", label: "Align left", icon: "AlignLeft", group: "Alignment", run: () => ops.setStyle({ align: st().align === "left" ? undefined : "left" }, "Align"), active: () => st().align === "left" },
  { id: "align.center", label: "Centre", icon: "AlignCenter", group: "Alignment", run: () => ops.setStyle({ align: st().align === "center" ? undefined : "center" }, "Align"), active: () => st().align === "center" },
  { id: "align.right", label: "Align right", icon: "AlignRight", group: "Alignment", run: () => ops.setStyle({ align: st().align === "right" ? undefined : "right" }, "Align"), active: () => st().align === "right" },
  { id: "valign.top", label: "Top align", icon: "AlignVerticalJustifyStart", group: "Alignment", run: () => ops.setStyle({ valign: "top" }, "Align"), active: () => st().valign === "top" },
  { id: "valign.middle", label: "Middle align", icon: "AlignVerticalJustifyCenter", group: "Alignment", run: () => ops.setStyle({ valign: "middle" }, "Align"), active: () => st().valign === "middle" },
  { id: "valign.bottom", label: "Bottom align", icon: "AlignVerticalJustifyEnd", group: "Alignment", run: () => ops.setStyle({ valign: undefined }, "Align"), active: () => !st().valign || st().valign === "bottom" },
  { id: "fmt.wrap", label: "Wrap text", icon: "WrapText", group: "Alignment", run: () => ops.toggleStyle("wrap"), active: () => !!st().wrap },
  { id: "fmt.indent", label: "Increase indent", icon: "IndentIncrease", group: "Alignment", run: () => indent(1) },
  { id: "fmt.outdent", label: "Decrease indent", icon: "IndentDecrease", group: "Alignment", run: () => indent(-1) },
  { id: "fmt.merge", label: "Merge & Centre", icon: "TableCellsMerge", group: "Alignment", run: () => ops.mergeCells(S.wb.mergeAt(S.wb.sheet, S.sel.active.row, S.sel.active.col) ? "unmerge" : "center"), active: () => !!S.wb.mergeAt(S.wb.sheet, S.sel.active.row, S.sel.active.col) },
  { id: "fmt.mergeAcross", label: "Merge across", icon: "TableCellsMerge", group: "Alignment", run: () => ops.mergeCells("across") },
  { id: "fmt.mergeCells", label: "Merge cells", icon: "TableCellsMerge", group: "Alignment", run: () => ops.mergeCells("merge") },
  { id: "fmt.unmerge", label: "Unmerge cells", icon: "TableCellsSplit", group: "Alignment", run: () => ops.mergeCells("unmerge") },

  // Number
  { id: "num.general", label: "General", icon: "Hash", group: "Number", shortcut: "Ctrl+Shift+~", run: () => numFmt(undefined) },
  { id: "num.number", label: "Number format", icon: "Hash", group: "Number", shortcut: "Ctrl+Shift+!", run: () => numFmt("#,##0.00") },
  { id: "num.currency", label: "Currency format", icon: "PoundSterling", group: "Number", shortcut: "Ctrl+Shift+$", run: () => numFmt(currencyFormat(sym())) },
  { id: "num.accounting", label: "Accounting format", icon: "PoundSterling", group: "Number", run: () => numFmt(accountingFormat(sym())) },
  { id: "num.percent", label: "Percent style", icon: "Percent", group: "Number", shortcut: "Ctrl+Shift+%", run: () => numFmt("0%") },
  { id: "num.comma", label: "Comma style", icon: "Quote", group: "Number", run: () => numFmt('_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-') },
  { id: "num.date", label: "Short date", icon: "Calendar", group: "Number", shortcut: "Ctrl+Shift+#", run: () => numFmt("dd/mm/yyyy") },
  { id: "num.longDate", label: "Long date", icon: "CalendarDays", group: "Number", run: () => numFmt("dddd, d mmmm yyyy") },
  { id: "num.time", label: "Time", icon: "Clock", group: "Number", shortcut: "Ctrl+Shift+@", run: () => numFmt("hh:mm:ss") },
  { id: "num.text", label: "Text format", icon: "Type", group: "Number", run: () => numFmt("@") },
  { id: "num.scientific", label: "Scientific", icon: "Superscript", group: "Number", run: () => numFmt("0.00E+00") },
  { id: "num.fraction", label: "Fraction", icon: "Divide", group: "Number", run: () => numFmt("# ?/?") },
  { id: "num.decInc", label: "Increase decimal", icon: "ArrowRightFromLine", group: "Number", run: () => stepDec(1) },
  { id: "num.decDec", label: "Decrease decimal", icon: "ArrowLeftFromLine", group: "Number", run: () => stepDec(-1) },

  // Borders
  ...([
    ["all", "All borders", "Grid2x2"], ["outside", "Outside borders", "Square"], ["thickOutside", "Thick outside borders", "SquareDashedBottom"],
    ["bottom", "Bottom border", "PanelBottom"], ["top", "Top border", "PanelTop"], ["left", "Left border", "PanelLeft"], ["right", "Right border", "PanelRight"],
    ["doubleBottom", "Bottom double border", "PanelBottomDashed"], ["thickBottom", "Thick bottom border", "PanelBottom"], ["inside", "Inside borders", "Grid2x2"], ["none", "No border", "SquareDashed"],
  ] as const).map(([p, label, ic]) => ({ id: `border.${p}`, label, icon: ic, group: "Borders", run: () => ops.applyBorders(p), shortcut: p === "outside" ? "Ctrl+Shift+&" : p === "none" ? "Ctrl+Shift+_" : undefined })),

  // Cells
  { id: "cells.insertRows", label: "Insert sheet rows", icon: "BetweenHorizontalStart", group: "Cells", run: () => ops.insertRowsOrCols("row") },
  { id: "cells.insertCols", label: "Insert sheet columns", icon: "BetweenVerticalStart", group: "Cells", run: () => ops.insertRowsOrCols("col") },
  { id: "cells.deleteRows", label: "Delete sheet rows", icon: "Rows3", group: "Cells", run: () => ops.deleteRowsOrCols("row") },
  { id: "cells.deleteCols", label: "Delete sheet columns", icon: "Columns3", group: "Cells", run: () => ops.deleteRowsOrCols("col") },
  { id: "cells.insert", label: "Insert", icon: "Plus", group: "Cells", shortcut: "Ctrl+Shift++", hidden: true, run: () => {
    const r = normRange(curRange());
    if (r.c1 === 0 && r.c2 === MAX_COLS - 1) ops.insertRowsOrCols("row");
    else if (r.r1 === 0 && r.r2 === MAX_ROWS - 1) ops.insertRowsOrCols("col");
    else dlg.insertDeleteMenu("insert");
  } },
  { id: "cells.delete", label: "Delete", icon: "Minus", group: "Cells", shortcut: "Ctrl+-", hidden: true, run: () => {
    const r = normRange(curRange());
    if (r.c1 === 0 && r.c2 === MAX_COLS - 1) ops.deleteRowsOrCols("row");
    else if (r.r1 === 0 && r.r2 === MAX_ROWS - 1) ops.deleteRowsOrCols("col");
    else dlg.insertDeleteMenu("delete");
  } },
  { id: "cells.rowHeight", label: "Row height…", icon: "MoveVertical", group: "Cells", run: () => dlg.sizePrompt("row") },
  { id: "cells.colWidth", label: "Column width…", icon: "MoveHorizontal", group: "Cells", run: () => dlg.sizePrompt("col") },
  { id: "cells.autofitRow", label: "AutoFit row height", icon: "FoldVertical", group: "Cells", run: () => ops.autofitSelection("row") },
  { id: "cells.autofitCol", label: "AutoFit column width", icon: "FoldHorizontal", group: "Cells", run: () => ops.autofitSelection("col") },
  { id: "cells.hideRows", label: "Hide rows", icon: "EyeOff", group: "Cells", shortcut: "Ctrl+9", run: () => ops.hideSelected("row", true) },
  { id: "cells.unhideRows", label: "Unhide rows", icon: "Eye", group: "Cells", shortcut: "Ctrl+Shift+(", run: () => ops.hideSelected("row", false) },
  { id: "cells.hideCols", label: "Hide columns", icon: "EyeOff", group: "Cells", shortcut: "Ctrl+0", run: () => ops.hideSelected("col", true) },
  { id: "cells.unhideCols", label: "Unhide columns", icon: "Eye", group: "Cells", run: () => ops.hideSelected("col", false) },
  { id: "cells.selectRow", label: "Select entire row", icon: "Rows3", group: "Cells", shortcut: "Shift+Space", hidden: true, run: () => selectWhole("row") },
  { id: "cells.selectCol", label: "Select entire column", icon: "Columns3", group: "Cells", shortcut: "Ctrl+Space", hidden: true, run: () => selectWhole("col") },

  // Sheets
  { id: "sheet.insert", label: "Insert sheet", icon: "FilePlus2", group: "Sheet", shortcut: "Shift+F11", run: () => book.insertSheet() },
  { id: "sheet.delete", label: "Delete sheet", icon: "FileX2", group: "Sheet", run: () => book.deleteSheet(S.wb.active), enabled: () => S.wb.sheets.length > 1 },
  { id: "sheet.rename", label: "Rename sheet…", icon: "PenLine", group: "Sheet", run: () => book.renameSheetPrompt(S.wb.active) },
  { id: "sheet.duplicate", label: "Duplicate sheet", icon: "Copy", group: "Sheet", run: () => book.duplicateSheet(S.wb.active) },
  { id: "sheet.hide", label: "Hide sheet", icon: "EyeOff", group: "Sheet", run: () => book.hideSheet(S.wb.active) },
  { id: "sheet.unhide", label: "Unhide sheets…", icon: "Eye", group: "Sheet", run: () => book.unhideSheets(), enabled: () => S.wb.sheets.some((s) => s.hidden === "hidden") },
  { id: "sheet.next", label: "Next sheet", icon: "ChevronRight", group: "Sheet", shortcut: "Ctrl+PageDown", run: () => switchSheet(1) },
  { id: "sheet.prev", label: "Previous sheet", icon: "ChevronLeft", group: "Sheet", shortcut: "Ctrl+PageUp", run: () => switchSheet(-1) },

  // Editing group / formulas
  { id: "fn.autosum", label: "AutoSum", icon: "Sigma", group: "Formulas", shortcut: "Alt+=", run: () => ops.autoSum("SUM") },
  { id: "fn.average", label: "Average", icon: "Sigma", group: "Formulas", run: () => ops.autoSum("AVERAGE") },
  { id: "fn.count", label: "Count numbers", icon: "Sigma", group: "Formulas", run: () => ops.autoSum("COUNT") },
  { id: "fn.max", label: "Max", icon: "Sigma", group: "Formulas", run: () => ops.autoSum("MAX") },
  { id: "fn.min", label: "Min", icon: "Sigma", group: "Formulas", run: () => ops.autoSum("MIN") },
  { id: "fn.insert", label: "Insert Function…", icon: "SquareFunction", group: "Formulas", shortcut: "Shift+F3", run: () => dlg.showInsertFunction() },
  { id: "fn.recalc", label: "Calculate now", icon: "Calculator", group: "Formulas", shortcut: "F9", run: () => { S.wb.invalidate(); S.refresh(); toast("Recalculated"); } },
  { id: "view.formulas", label: "Show formulas", icon: "FunctionSquare", group: "Formulas", shortcut: "Ctrl+`", run: () => { S.showFormulas = !S.showFormulas; S.refresh(); }, active: () => S.showFormulas },
  { id: "name.define", label: "Define name…", icon: "Tag", group: "Formulas", run: () => dlg.defineName() },
  { id: "name.manager", label: "Name Manager…", icon: "Tags", group: "Formulas", shortcut: "Ctrl+F3", run: () => dlg.nameManager() },

  // Insert
  { id: "ins.chart", label: "Insert chart…", icon: "ChartColumn", group: "Insert", run: () => import("./features/charts").then((m) => m.insertChartDialog()) },
  ...(["column", "bar", "line", "pie", "area", "scatter", "doughnut"] as const).map((t) => ({
    id: `ins.chart.${t}`, label: `Insert ${t} chart`, group: "Insert",
    icon: ({ column: "ChartColumn", bar: "ChartBar", line: "ChartLine", pie: "ChartPie", area: "ChartArea", scatter: "ChartScatter", doughnut: "Donut" } as Record<string, string>)[t],
    run: () => import("./features/charts").then((m) => m.insertChart(t)),
  })),
  { id: "ins.note", label: "New note", icon: "StickyNote", group: "Insert", shortcut: "Shift+F2", run: () => dlg.editNote() },
  { id: "ins.link", label: "Link…", icon: "Link", group: "Insert", shortcut: "Ctrl+K", run: () => dlg.editLink() },
  { id: "ins.symbol", label: "Symbol", icon: "Omega", group: "Insert", run: (a) => dlg.symbolMenu(a) },
  { id: "ins.date", label: "Insert today's date", icon: "CalendarPlus", group: "Insert", shortcut: "Ctrl+;", run: () => insertNow("date") },
  { id: "ins.time", label: "Insert current time", icon: "Clock", group: "Insert", shortcut: "Ctrl+Shift+:", run: () => insertNow("time") },

  // Page layout
  { id: "layout.setup", label: "Page setup…", icon: "Settings2", group: "Page Layout", run: () => dlg.showPageSetup() },
  { id: "layout.portrait", label: "Portrait", icon: "RectangleVertical", group: "Page Layout", run: () => dlg.setPrint({ orientation: "portrait" }), active: () => S.wb.sheet.print.orientation === "portrait" },
  { id: "layout.landscape", label: "Landscape", icon: "RectangleHorizontal", group: "Page Layout", run: () => dlg.setPrint({ orientation: "landscape" }), active: () => S.wb.sheet.print.orientation === "landscape" },
  { id: "layout.gridlines", label: "Print gridlines", icon: "Grid3x3", group: "Page Layout", run: () => dlg.setPrint({ gridlines: !S.wb.sheet.print.gridlines }), active: () => S.wb.sheet.print.gridlines },
  { id: "layout.headings", label: "Print headings", icon: "Heading", group: "Page Layout", run: () => dlg.setPrint({ headings: !S.wb.sheet.print.headings }), active: () => S.wb.sheet.print.headings },
  { id: "layout.fitWidth", label: "Fit all columns on one page", icon: "Shrink", group: "Page Layout", run: () => dlg.setPrint({ fitWidth: !S.wb.sheet.print.fitWidth }), active: () => S.wb.sheet.print.fitWidth },
  { id: "layout.printArea", label: "Set print area", icon: "Crop", group: "Page Layout", run: () => { dlg.setPrint({ area: rangeAddr(ops.selectedRanges()[0]) }); toast("Print area set"); } },
  { id: "layout.clearPrintArea", label: "Clear print area", icon: "SquareX", group: "Page Layout", run: () => dlg.setPrint({ area: undefined }), enabled: () => !!S.wb.sheet.print.area },
  { id: "layout.headerFooter", label: "Header & footer…", icon: "PanelTop", group: "Page Layout", run: () => dlg.showHeaderFooter() },
  { id: "view.gridlines", label: "Show gridlines", icon: "Grid3x3", group: "View", run: () => ops.tx("Gridlines", () => { S.wb.sheet.showGrid = !S.wb.sheet.showGrid; }), active: () => S.wb.sheet.showGrid },

  // Data
  { id: "data.sortAsc", label: "Sort A to Z", icon: "ArrowDownAZ", group: "Data", run: () => ops.sortBy(false) },
  { id: "data.sortDesc", label: "Sort Z to A", icon: "ArrowDownZA", group: "Data", run: () => ops.sortBy(true) },
  { id: "data.sort", label: "Custom sort…", icon: "ArrowUpDown", group: "Data", run: () => dlg.showSort() },
  { id: "data.filter", label: "Filter", icon: "Filter", group: "Data", shortcut: "Ctrl+Shift+L", run: () => import("./features/filter").then((m) => m.toggleFilter()), active: () => !!S.wb.sheet.filter },
  { id: "data.clearFilter", label: "Clear filters", icon: "FilterX", group: "Data", run: () => import("./features/filter").then((m) => m.clearFilters()), enabled: () => !!S.wb.sheet.filter },
  { id: "data.removeDup", label: "Remove duplicates", icon: "CopyMinus", group: "Data", run: () => ops.removeDuplicates() },
  { id: "data.textToCols", label: "Text to columns…", icon: "Columns3", group: "Data", run: () => dlg.showTextToColumns() },
  { id: "data.condFormat", label: "Conditional formatting", icon: "Highlighter", group: "Data", run: (a) => dlg.condFormatMenu(a) },
  { id: "data.clearCond", label: "Clear conditional formatting", icon: "Eraser", group: "Data", run: () => dlg.clearCondFormats(), enabled: () => S.wb.sheet.cond.length > 0 },

  { id: "data.validation", label: "Data validation…", icon: "ListChecks", group: "Data", run: () => validationDialog(), active: () => !!validationAt(S.wb.sheet, S.sel.active.row, S.sel.active.col) },
  { id: "data.dropdown", label: "Drop-down list…", icon: "ChevronsUpDown", group: "Data", run: () => validationDialog("list") },
  { id: "data.pick", label: "Pick from the list", icon: "ChevronDown", group: "Data", shortcut: "Alt+Down", run: () => openList() },
  { id: "data.goalSeek", label: "Goal Seek…", icon: "Target", group: "Data", run: () => import("./features/goalseek").then((m) => m.goalSeekDialog()) },
  { id: "data.check", label: "Workbook Check", icon: "ShieldCheck", group: "Review", run: () => import("./panels/check").then((m) => m.openCheck()), active: () => paneOpen("check") },
  { id: "ins.pivot", label: "PivotTable", icon: "Table2", group: "Insert", run: () => import("./panels/pivot").then((m) => m.openPivot()), active: () => paneOpen("pivot") },
  ...([["line", "ChartLine", "Line"], ["column", "ChartColumn", "Column"], ["winloss", "ChartNoAxesColumn", "Win/loss"]] as const).map(([t, ic, l]) => ({ id: `ins.spark.${t}`, label: `${l} sparklines…`, icon: ic, group: "Insert", run: () => sparklineDialog(t) })),
  { id: "ins.spark.clear", label: "Clear sparklines", icon: "Eraser", group: "Insert", run: () => clearSparklines(), enabled: () => S.wb.sheet.sparklines.length > 0 },

  // Review
  { id: "rev.note", label: "New / edit note", icon: "StickyNote", group: "Review", run: () => dlg.editNote() },
  { id: "rev.deleteNote", label: "Delete note", icon: "MessageSquareX", group: "Review", run: () => ops.clear("notes") },
  { id: "rev.nextNote", label: "Next note", icon: "ChevronRight", group: "Review", run: () => dlg.gotoNote(1) },
  { id: "rev.prevNote", label: "Previous note", icon: "ChevronLeft", group: "Review", run: () => dlg.gotoNote(-1) },
  { id: "rev.stats", label: "Workbook statistics", icon: "ChartNoAxesColumn", group: "Review", run: () => dlg.showStatistics() },

  // View
  { id: "view.freeze", label: "Freeze panes", icon: "Snowflake", group: "View", run: () => ops.freeze("panes"), active: () => !!(S.wb.sheet.freeze.rows || S.wb.sheet.freeze.cols) },
  { id: "view.freezeRow", label: "Freeze top row", icon: "PanelTop", group: "View", run: () => ops.freeze("row") },
  { id: "view.freezeCol", label: "Freeze first column", icon: "PanelLeft", group: "View", run: () => ops.freeze("col") },
  { id: "view.unfreeze", label: "Unfreeze panes", icon: "Sun", group: "View", run: () => ops.freeze("none") },
  { id: "view.headings", label: "Show headings", icon: "Heading", group: "View", run: () => { S.showHeadings = !S.showHeadings; S.refresh(); }, active: () => S.showHeadings },
  { id: "view.formulaBar", label: "Show formula bar", icon: "PanelTop", group: "View", run: () => { S.showFormulaBar = !S.showFormulaBar; S.refresh(); }, active: () => S.showFormulaBar },
  { id: "view.zoomIn", label: "Zoom in", icon: "ZoomIn", group: "View", shortcut: "Ctrl+Shift+=", run: () => setZoom(S.zoom + 0.1) },
  { id: "view.zoomOut", label: "Zoom out", icon: "ZoomOut", group: "View", shortcut: "Ctrl+Alt+-", run: () => setZoom(S.zoom - 0.1) },
  { id: "view.zoom100", label: "Zoom to 100%", icon: "Search", group: "View", shortcut: "Ctrl+Alt+0", run: () => setZoom(1) },
  { id: "view.zoomSel", label: "Zoom to selection", icon: "Scan", group: "View", run: () => import("./ui/zoom").then((m) => m.zoomToSelection()) },
  { id: "view.dark", label: "Dark mode", icon: "Moon", group: "View", run: () => setDark(!S.settings.darkMode), active: () => S.settings.darkMode },
  { id: "view.fullscreen", label: "Full screen", icon: "Maximize", group: "View", shortcut: "F11", run: () => window.api.toggleFullscreen() },
  { id: "view.palette", label: "Command palette", icon: "Command", group: "View", shortcut: "Ctrl+Shift+P", run: () => import("./ui/palette").then((m) => m.openPalette()) },

  // AI
  { id: "ai.pane", label: "AI Assistant", icon: "Sparkles", group: "AI", shortcut: "Ctrl+Shift+A", run: () => ai.toggleAiPane(), active: () => document.body.classList.contains("show-ai") },
  { id: "ai.formula", label: "AI: Write a formula…", icon: "SquareFunction", group: "AI", run: () => ai.formulaHelper() },
  { id: "ai.explain", label: "AI: Explain this formula", icon: "MessageCircleQuestion", group: "AI", run: () => ai.explainFormula() },
  { id: "ai.analyse", label: "AI: Analyse data", icon: "ChartSpline", group: "AI", run: () => ai.analyseData() },
  { id: "ai.generate", label: "AI: Create a table…", icon: "TableProperties", group: "AI", run: async () => { const q = await prompt("Create a table with AI", "What should the table contain?", "", "e.g. A monthly household budget with categories and amounts"); if (q) ai.generateTable(q); } },
  { id: "ai.clean", label: "AI: Clean up data", icon: "Brush", group: "AI", run: () => ai.cleanData() },
  { id: "ai.chart", label: "AI: Suggest a chart", icon: "ChartPie", group: "AI", run: () => ai.suggestChart() },
  { id: "ai.settings", label: "AI settings…", icon: "Settings", group: "AI", run: () => dlg.showOptions("ai") },

  // Help
  { id: "help.shortcuts", label: "Keyboard shortcuts", icon: "Keyboard", group: "Help", shortcut: "F1", run: () => dlg.showShortcuts() },
  { id: "help.updates", label: "Check for updates", icon: "RefreshCw", group: "Help", run: () => import("./features/updates").then((m) => m.checkForUpdatesNow()) },
  { id: "help.about", label: "About A.S.D Excel", icon: "Info", group: "Help", run: () => dlg.showAbout() },
];

export const COMMANDS = new Map(C.map((c) => [c.id, c]));

export function run(id: string, anchor?: HTMLElement) {
  const c = COMMANDS.get(id);
  if (!c) throw new Error(`Unknown command ${id}`);
  if (c.enabled && !c.enabled()) return;
  return c.run(anchor);
}

// ---------- keyboard shortcuts ----------

const KEYMAP: Record<string, string> = {
  "ctrl+n": "file.new", "ctrl+o": "file.open", "ctrl+s": "file.save", "f12": "file.saveAs", "ctrl+p": "file.print",
  "ctrl+z": "edit.undo", "ctrl+y": "edit.redo", "ctrl+shift+z": "edit.redo",
  "ctrl+f": "edit.find", "ctrl+h": "edit.replace", "ctrl+g": "edit.goto", "f5": "edit.goto", "ctrl+a": "edit.selectAll",
  "ctrl+d": "edit.fillDown", "ctrl+r": "edit.fillRight", "ctrl+alt+v": "edit.pasteSpecial", "ctrl+shift+v": "edit.pasteValues",
  "ctrl+b": "fmt.bold", "ctrl+i": "fmt.italic", "ctrl+u": "fmt.underline", "ctrl+5": "fmt.strike", "ctrl+1": "fmt.cells",
  "ctrl+shift+~": "num.general", "ctrl+shift+`": "num.general", "ctrl+shift+!": "num.number", "ctrl+shift+1": "num.number",
  "ctrl+shift+$": "num.currency", "ctrl+shift+4": "num.currency", "ctrl+shift+%": "num.percent", "ctrl+shift+5": "num.percent",
  "ctrl+shift+#": "num.date", "ctrl+shift+3": "num.date", "ctrl+shift+@": "num.time", "ctrl+shift+2": "num.time",
  "ctrl+shift+&": "border.outside", "ctrl+shift+7": "border.outside", "ctrl+shift+_": "border.none", "ctrl+shift+-": "border.none",
  "ctrl+;": "ins.date", "ctrl+shift+:": "ins.time", "ctrl+shift+;": "ins.time", "ctrl+k": "ins.link", "shift+f2": "ins.note",
  "alt+=": "fn.autosum", "shift+f3": "fn.insert", "f9": "fn.recalc", "ctrl+`": "view.formulas", "ctrl+f3": "name.manager",
  "ctrl+shift+l": "data.filter", "ctrl+9": "cells.hideRows", "ctrl+0": "cells.hideCols", "ctrl+shift+(": "cells.unhideRows", "ctrl+shift+9": "cells.unhideRows",
  "ctrl+-": "cells.delete", "ctrl+shift++": "cells.insert", "ctrl+shift+=": "cells.insert", "ctrl++": "cells.insert",
  "ctrl+ ": "cells.selectCol", "shift+ ": "cells.selectRow",
  "shift+f11": "sheet.insert", "ctrl+pagedown": "sheet.next", "ctrl+pageup": "sheet.prev",
  "alt+arrowdown": "data.pick", "ctrl+shift+a": "ai.pane", "ctrl+shift+p": "view.palette", "f11": "view.fullscreen", "f1": "help.shortcuts",
  "ctrl+alt+=": "view.zoomIn", "ctrl+alt+-": "view.zoomOut", "ctrl+alt+0": "view.zoom100",
};

export function comboOf(ev: KeyboardEvent) {
  const k = ev.key.length === 1 ? ev.key.toLowerCase() : ev.key.toLowerCase();
  return `${ev.ctrlKey || ev.metaKey ? "ctrl+" : ""}${ev.altKey ? "alt+" : ""}${ev.shiftKey ? "shift+" : ""}${k}`;
}

export function handleShortcut(ev: KeyboardEvent): boolean {
  if (document.querySelector(".overlay")) return false;
  const id = KEYMAP[comboOf(ev)];
  if (!id) return false;
  ev.preventDefault();
  run(id);
  return true;
}

export function shortcutFor(id: string) {
  return COMMANDS.get(id)?.shortcut;
}

void dateToSerial;
void redraw;
void scrollToCell;
