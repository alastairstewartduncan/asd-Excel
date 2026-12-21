// The ribbon: tabs, groups and controls laid out the way Excel users expect.
import { S } from "../state";
import { COMMANDS, FONT_SIZES, run } from "../commands";
import { h, icon, popupMenu } from "./dom";
import { FORMAT_PRESETS } from "../engine/format";
import { CATEGORIES, HELP } from "../engine/library";
import { MARGIN_PRESETS } from "../dialogs";
import { CHART_TYPES } from "../features/charts";
import { focusGrid } from "../grid/grid";
import { startEdit } from "../grid/editor";
import * as ops from "../ops";
import { MOBILE } from "../platform";

type Control = HTMLElement;
type MenuItem = Parameters<typeof popupMenu>[1][number];

function cmdButton(id: string, size: "big" | "small" | "tiny" = "small", label?: string): Control {
  const c = COMMANDS.get(id);
  if (!c) throw new Error(id);
  const text = label ?? c.label;
  const tip = `${c.label}${c.shortcut ? ` (${c.shortcut})` : ""}`;
  return h("button",
    { class: `rb rb-${size}`, "data-cmd": id, title: tip, "aria-label": c.label, onclick: (ev: MouseEvent) => { run(id, ev.currentTarget as HTMLElement); refocus(); } },
    icon(c.icon ?? "Square", size === "big" ? 26 : 16),
    size === "tiny" ? null : h("span", { class: "rb-label" }, text));
}

/** After a ribbon click, typing should go back to the grid. */
function refocus() {
  if (!document.querySelector(".overlay, .popup") && !document.body.classList.contains("show-backstage")) setTimeout(() => {
    if (!document.querySelector(".overlay, .popup")) focusGrid();
  }, 0);
}

function dropButton(label: string, ico: string, onOpen: (anchor: HTMLElement) => void, size: "big" | "small" = "big", title?: string): Control {
  const btn: HTMLButtonElement = h("button",
    { class: `rb rb-${size} rb-drop`, title: title ?? label, onclick: () => onOpen(btn) },
    icon(ico, size === "big" ? 26 : 16),
    h("span", { class: "rb-label" }, label, icon("ChevronDown", 10)));
  return btn;
}

/** A command button with a drop-down arrow beside it. */
function splitButton(id: string, items: () => MenuItem[], size: "tiny" | "small" = "tiny", label?: string): Control {
  const main = cmdButton(id, size, label);
  const arrow: HTMLButtonElement = h("button", { class: "rb rb-arrow", title: "More options", onclick: () => popupMenu(arrow, items()) }, icon("ChevronDown", 10));
  return h("div", { class: "rb-split" }, main, arrow);
}

/** A big button with its drop-down arrow underneath, like Excel's Paste. */
function bigSplit(id: string, label: string, items: () => MenuItem[]): Control {
  const c = COMMANDS.get(id)!;
  const main = h("button", { class: "rb rb-big", "data-cmd": id, title: `${c.label}${c.shortcut ? ` (${c.shortcut})` : ""}`, onclick: () => { run(id); refocus(); } }, icon(c.icon ?? "Square", 26));
  const arrow: HTMLButtonElement = h("button", { class: "rb rb-arrow-big", title: `${label} options`, onclick: () => popupMenu(arrow, items()) }, label, icon("ChevronDown", 10));
  return h("div", { class: "rb-split-big" }, main, arrow);
}

function menuItems(ids: string[]): MenuItem[] {
  return ids.map((id) => {
    if (id === "sep") return "sep";
    const c = COMMANDS.get(id)!;
    return { label: c.label, icon: c.icon, hint: c.shortcut, run: () => { run(id); refocus(); }, checked: c.active?.() };
  });
}

function group(name: string, ...controls: (Control | Control[])[]): HTMLElement {
  return h("div", { class: "rb-group" }, h("div", { class: "rb-group-body" }, ...controls.flat()), h("div", { class: "rb-group-name" }, name));
}

function stack(...controls: Control[]): HTMLElement {
  return h("div", { class: "rb-stack" }, ...controls);
}

function row(...controls: Control[]): HTMLElement {
  return h("div", { class: "rb-row" }, ...controls);
}

// ---------- font controls ----------

const COMMON_FONTS = [
  "Aptos", "Aptos Narrow", "Arial", "Arial Black", "Bahnschrift", "Calibri", "Calibri Light", "Cambria", "Candara", "Century Gothic",
  "Comic Sans MS", "Consolas", "Constantia", "Corbel", "Courier New", "Franklin Gothic Medium", "Garamond", "Georgia", "Gill Sans MT",
  "Impact", "Lucida Console", "Palatino Linotype", "Segoe UI", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana",
];

let fontList: string[] = COMMON_FONTS;

export async function loadSystemFonts() {
  try {
    if (!window.queryLocalFonts) return;
    const fonts = await window.queryLocalFonts();
    const families = [...new Set(fonts.map((f) => f.family))].sort((a, b) => a.localeCompare(b));
    if (families.length) fontList = families;
  } catch {
    /* permission refused: keep the common list */
  }
}

/** An editable drop-down like Excel's font boxes: type a value or pick one from the list. */
function comboBox(opts: { id: string; className: string; title: string; items: () => string[]; renderItem?: (v: string) => HTMLElement | string; onPick: (v: string) => void }): HTMLElement {
  const input = h("input", { class: `rb-input ${opts.className}`, id: opts.id, title: opts.title, spellcheck: false, autocomplete: "off" }) as HTMLInputElement;
  const list = h("div", { class: "combo-list", role: "listbox" });
  const arrow = h("button", { class: "combo-arrow", title: opts.title, tabindex: "-1" }, icon("ChevronDown", 12));
  const wrap = h("div", { class: `rb-combo ${opts.className}-combo` }, input, arrow);
  let open = false;
  let active = -1;
  let shown: string[] = [];
  let typed = false;

  const render = (filter: string) => {
    const all = opts.items();
    const f = filter.trim().toLowerCase();
    shown = f && typed ? [...all.filter((v) => v.toLowerCase().startsWith(f)), ...all.filter((v) => !v.toLowerCase().startsWith(f) && v.toLowerCase().includes(f))] : all;
    list.innerHTML = "";
    shown.forEach((v) => {
      const item = h("div", { class: "combo-item", role: "option" }, opts.renderItem ? opts.renderItem(v) : v);
      item.addEventListener("mousedown", (e) => {
        e.preventDefault();
        pick(v);
      });
      list.append(item);
    });
    if (!shown.length) list.append(h("div", { class: "combo-empty" }, "No matches"));
    const cur = input.value.trim().toLowerCase();
    active = typed ? (shown.length ? 0 : -1) : shown.findIndex((v) => v.toLowerCase() === cur);
    highlight();
  };
  const highlight = () => {
    list.querySelectorAll(".combo-item").forEach((el, i) => el.classList.toggle("active", i === active));
    (list.children[active] as HTMLElement | undefined)?.scrollIntoView({ block: "nearest" });
  };
  const show = () => {
    if (!open) {
      document.querySelectorAll(".combo-list").forEach((l) => l.remove());
      const r = wrap.getBoundingClientRect();
      // Open upwards when there's more room above (the ribbon is at the bottom of the screen on phones).
      const below = window.innerHeight - r.bottom - 8;
      const up = below < 240 && r.top > below;
      Object.assign(list.style, {
        left: `${Math.max(4, Math.min(r.left, window.innerWidth - Math.max(r.width, 240) - 4))}px`,
        top: up ? "" : `${r.bottom + 1}px`,
        bottom: up ? `${window.innerHeight - r.top + 1}px` : "",
        maxHeight: `${Math.min(360, up ? r.top - 8 : below)}px`,
        minWidth: `${Math.max(r.width, opts.className === "font-family" ? 240 : 60)}px`,
      });
      document.body.append(list);
      open = true;
    }
    render(input.value);
    (list.children[active] as HTMLElement | undefined)?.scrollIntoView({ block: "center" });
  };
  const hide = () => {
    list.remove();
    open = false;
    typed = false;
  };
  const pick = (v: string) => {
    input.value = v;
    hide();
    opts.onPick(v);
    focusGrid();
  };
  arrow.addEventListener("mousedown", (e) => {
    e.preventDefault();
    if (open) hide();
    else {
      typed = false;
      input.focus();
      input.select();
      show();
    }
  });
  input.addEventListener("mousedown", () => {
    if (!open) setTimeout(() => { typed = false; show(); }, 0);
  });
  input.addEventListener("focus", () => input.select());
  input.addEventListener("blur", () => setTimeout(hide, 120));
  input.addEventListener("input", () => {
    typed = true;
    if (!open) show();
    else render(input.value);
  });
  input.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault();
      if (!open) return show();
      if (!shown.length) return;
      active = e.key === "ArrowDown" ? Math.min(shown.length - 1, active + 1) : Math.max(0, active - 1);
      highlight();
      input.value = shown[active];
      input.select();
    } else if (e.key === "Enter") {
      e.preventDefault();
      const v = open && active >= 0 && typed ? shown[active] : input.value.trim();
      if (v) pick(v);
      else hide();
    } else if (e.key === "Escape") {
      e.preventDefault();
      hide();
      focusGrid();
    } else if (e.key === "Tab") hide();
  });
  window.addEventListener("resize", hide);
  return wrap;
}

function fontFamilyBox(): HTMLElement {
  return comboBox({
    id: "font-family", className: "font-family", title: "Font",
    items: () => fontList,
    renderItem: (v) => h("span", { style: `font-family:"${v.replace(/"/g, "")}", "Segoe UI", sans-serif;font-size:14px` }, v),
    onPick: (v) => ops.setStyle({ font: v === S.wb.opts.defaultFont ? undefined : v }, "Font"),
  });
}

function fontSizeBox(): HTMLElement {
  return comboBox({
    id: "font-size", className: "font-size", title: "Font size",
    items: () => FONT_SIZES.map(String),
    onPick: (raw) => {
      const v = parseFloat(raw);
      if (v > 0 && v <= 409) ops.setStyle({ size: v === S.wb.opts.defaultFontSize ? undefined : v }, "Font Size");
    },
  });
}

const PALETTE = [
  "#000000", "#404040", "#7f7f7f", "#bfbfbf", "#d9d9d9", "#ffffff",
  "#c00000", "#ff0000", "#ffc000", "#ffff00", "#92d050", "#00b050",
  "#00b0f0", "#0070c0", "#002060", "#7030a0", "#107c41", "#ed7d31",
  "#f2dcdb", "#fde9d9", "#fff2cc", "#e2efda", "#ddebf7", "#ede7f6",
];

function colorSplit(kind: "text" | "fill"): HTMLElement {
  let last = kind === "text" ? "#c00000" : "#ffff00";
  const bar = h("span", { class: "color-bar", style: `background:${last}` });
  const apply = (c: string | null) => {
    if (c) {
      last = c;
      bar.style.background = c;
    }
    ops.setStyle(kind === "text" ? { color: c ?? undefined } : { fill: c ?? undefined }, kind === "text" ? "Font Colour" : "Fill Colour");
    focusGrid();
  };
  const main = h("button", { class: "rb rb-tiny", title: kind === "text" ? "Font colour" : "Fill colour", onclick: () => apply(last) },
    h("span", { class: "color-ico" }, icon(kind === "text" ? "Baseline" : "PaintBucket", 16), bar));
  const arrow: HTMLButtonElement = h("button", { class: "rb rb-arrow", title: "More colours", onclick: () => {
    const close = () => document.querySelectorAll(".popup").forEach((p) => p.remove());
    const sw = h("div", { class: "swatches" }, ...PALETTE.map((c) => h("button", { class: "swatch", style: `background:${c}`, title: c, onclick: () => { close(); apply(c); } })));
    const custom = h("input", { type: "color", value: last, onchange: (e: Event) => { close(); apply((e.target as HTMLInputElement).value); } });
    popupMenu(arrow, [
      sw, "sep",
      { label: kind === "text" ? "Automatic" : "No fill", icon: "Ban", run: () => apply(null) },
      h("label", { class: "popup-item" }, icon("Palette", 16), h("span", { class: "popup-label" }, "More colours…"), custom),
    ], { className: "wide" });
  } }, icon("ChevronDown", 10));
  return h("div", { class: "rb-split" }, main, arrow);
}

const BORDER_IDS = ["border.bottom", "border.top", "border.left", "border.right", "sep", "border.none", "border.all", "border.outside", "border.thickOutside", "border.inside", "sep", "border.doubleBottom", "border.thickBottom"];

function numberFormatBox(): HTMLElement {
  const sel = h("select", { class: "rb-input num-format", id: "num-format", title: "Number format" }) as HTMLSelectElement;
  const fill = () => {
    sel.innerHTML = "";
    for (const p of FORMAT_PRESETS(S.settings?.currencySymbol ?? "£")) sel.append(h("option", { value: p.fmt }, p.label));
    sel.append(h("option", { value: "*custom" }, "More number formats…"));
  };
  fill();
  sel.addEventListener("mousedown", fill);
  sel.addEventListener("change", () => {
    if (sel.value === "*custom") run("fmt.cells");
    else ops.setStyle({ numFmt: sel.value === "General" ? undefined : sel.value }, "Number Format");
    focusGrid();
  });
  return sel;
}

function functionMenu(anchor: HTMLElement, category: string) {
  const names = CATEGORIES[category] ?? [];
  popupMenu(anchor, [
    ...names.map((n) => ({ label: n, hint: HELP[n]?.[0]?.replace(/^[A-Z.0-9]+/, "").slice(0, 28), run: () => startEdit(`=${n}(`, "enter") })),
    "sep",
    { label: "Insert Function…", icon: "SquareFunction", run: () => run("fn.insert") },
  ], { className: "tall" });
}

function chartGallery(anchor: HTMLElement) {
  popupMenu(anchor, [
    ...CHART_TYPES.map((t) => ({ label: `${t.label} chart`, icon: t.icon, run: () => run(`ins.chart.${t.type}`) })),
    "sep",
    { label: "More options…", icon: "Settings2", run: () => run("ins.chart") },
  ]);
}

// ---------- tabs ----------

export interface Tab {
  id: string;
  label: string;
  build: () => HTMLElement[];
  contextual?: () => boolean;
}

export const TABS: Tab[] = [
  {
    id: "home",
    label: "Home",
    build: () => [
      group("Clipboard",
        bigSplit("edit.paste", "Paste", () => menuItems(["edit.paste", "edit.pasteValues", "edit.pasteFormulas", "edit.pasteFormats", "edit.pasteNoBorders", "edit.pasteWidths", "edit.pasteTranspose"])),
        stack(cmdButton("edit.cut"), cmdButton("edit.copy"), cmdButton("edit.painter"))),
      group("Font",
        stack(
          row(fontFamilyBox(), fontSizeBox(), cmdButton("fmt.grow", "tiny"), cmdButton("fmt.shrink", "tiny")),
          row(cmdButton("fmt.bold", "tiny"), cmdButton("fmt.italic", "tiny"), cmdButton("fmt.underline", "tiny"), cmdButton("fmt.strike", "tiny"),
            splitButton("border.bottom", () => menuItems(BORDER_IDS)), colorSplit("fill"), colorSplit("text")))),
      group("Alignment",
        stack(
          row(cmdButton("valign.top", "tiny"), cmdButton("valign.middle", "tiny"), cmdButton("valign.bottom", "tiny"), cmdButton("fmt.wrap", "small", "Wrap Text")),
          row(cmdButton("align.left", "tiny"), cmdButton("align.center", "tiny"), cmdButton("align.right", "tiny"), cmdButton("fmt.outdent", "tiny"), cmdButton("fmt.indent", "tiny"),
            splitButton("fmt.merge", () => menuItems(["fmt.merge", "fmt.mergeAcross", "fmt.mergeCells", "fmt.unmerge"]), "small", "Merge & Centre")))),
      group("Number",
        stack(
          row(numberFormatBox()),
          row(splitButton("num.accounting", () => [
            ...["£", "€", "$"].map((sym) => ({ label: `${sym} ${sym === "£" ? "English (UK)" : sym === "€" ? "Euro" : "US Dollar"}`, run: () => ops.setStyle({ numFmt: `_-${sym}* #,##0.00_-;-${sym}* #,##0.00_-;_-${sym}* "-"??_-;_-@_-` }, "Accounting") })),
            "sep" as const,
            { label: "More accounting formats…", run: () => run("fmt.cells") },
          ]), cmdButton("num.percent", "tiny"), cmdButton("num.comma", "tiny"), cmdButton("num.decInc", "tiny"), cmdButton("num.decDec", "tiny")))),
      group("Styles",
        dropButton("Conditional Formatting", "Highlighter", (a) => run("data.condFormat", a)),
        dropButton("Format as Table", "Table", (a) => run("fmt.table", a)),
        dropButton("Cell Styles", "Palette", (a) => run("fmt.cellStyles", a))),
      group("Cells",
        dropButton("Insert", "BetweenHorizontalStart", (a) => popupMenu(a, [
          { label: "Insert cells…", icon: "Plus", run: () => run("cells.insert") }, ...menuItems(["cells.insertRows", "cells.insertCols", "sep", "sheet.insert"])])),
        dropButton("Delete", "Rows3", (a) => popupMenu(a, [
          { label: "Delete cells…", icon: "Minus", run: () => run("cells.delete") }, ...menuItems(["cells.deleteRows", "cells.deleteCols", "sep", "sheet.delete"])])),
        dropButton("Format", "SlidersHorizontal", (a) => popupMenu(a, menuItems([
          "cells.rowHeight", "cells.autofitRow", "cells.colWidth", "cells.autofitCol", "sep",
          "cells.hideRows", "cells.unhideRows", "cells.hideCols", "cells.unhideCols", "sep",
          "sheet.rename", "sheet.duplicate", "sheet.hide", "sheet.unhide", "sep", "fmt.cells"])))),
      group("Editing",
        stack(
          splitButton("fn.autosum", () => menuItems(["fn.autosum", "fn.average", "fn.count", "fn.max", "fn.min", "sep", "fn.insert"]), "small", "AutoSum"),
          dropButton("Fill", "ArrowDownToLine", (a) => popupMenu(a, menuItems(["edit.fillDown", "edit.fillRight", "edit.series"])), "small"),
          dropButton("Clear", "Eraser", (a) => popupMenu(a, menuItems(["edit.clearAll", "edit.clearFormats", "edit.clearContents", "edit.clearNotes", "edit.clearLinks"])), "small")),
        stack(
          dropButton("Sort & Filter", "ArrowDownWideNarrow", (a) => popupMenu(a, menuItems(["data.sortAsc", "data.sortDesc", "data.sort", "sep", "data.filter", "data.clearFilter"])), "small"),
          dropButton("Find & Select", "Search", (a) => popupMenu(a, menuItems(["edit.find", "edit.replace", "edit.goto"])), "small"))),
      group("AI", cmdButton("ai.pane", "big", "AI Assistant")),
    ],
  },
  {
    id: "insert",
    label: "Insert",
    build: () => [
      group("Tables", cmdButton("ins.pivot", "big", "PivotTable"), cmdButton("fmt.table", "big", "Table"), cmdButton("data.filter", "big", "Filter")),
      group("Charts",
        cmdButton("ins.chart", "big", "Recommended Charts"),
        stack(row(cmdButton("ins.chart.column", "tiny"), cmdButton("ins.chart.bar", "tiny"), cmdButton("ins.chart.line", "tiny")),
          row(cmdButton("ins.chart.pie", "tiny"), cmdButton("ins.chart.area", "tiny"), cmdButton("ins.chart.scatter", "tiny"))),
        dropButton("All Charts", "ChartNoAxesCombined", (a) => chartGallery(a))),
      group("Sparklines", stack(cmdButton("ins.spark.line", "small", "Line"), cmdButton("ins.spark.column", "small", "Column"), cmdButton("ins.spark.winloss", "small", "Win/Loss")), cmdButton("ins.spark.clear", "big", "Clear")),
      group("Links", cmdButton("ins.link", "big", "Link")),
      group("Notes", cmdButton("ins.note", "big", "Note")),
      group("Text", stack(cmdButton("ins.date", "small", "Date"), cmdButton("ins.time", "small", "Time"), dropButton("Symbol", "Omega", (a) => run("ins.symbol", a), "small")),
        cmdButton("layout.headerFooter", "big", "Header & Footer")),
      group("AI", cmdButton("ai.generate", "big", "Create Table"), cmdButton("ai.chart", "big", "Suggest Chart")),
    ],
  },
  {
    id: "layout",
    label: "Page Layout",
    build: () => [
      group("Page Setup",
        dropButton("Margins", "Ruler", (a) => popupMenu(a, [
          ...MARGIN_PRESETS.map((p) => ({ label: p.name, hint: `${p.mm.top}/${p.mm.left} mm`, run: () => import("../dialogs").then((d) => d.setPrint({ margins: p.mm })), checked: JSON.stringify(p.mm) === JSON.stringify(S.wb.sheet.print.margins) })),
          "sep",
          { label: "Custom Margins…", icon: "Settings2", run: () => run("layout.setup") },
        ])),
        dropButton("Orientation", "RectangleVertical", (a) => popupMenu(a, menuItems(["layout.portrait", "layout.landscape"]))),
        dropButton("Size", "FileText", (a) => popupMenu(a, (["A4", "A3", "A5", "Letter", "Legal"] as const).map((s) => ({ label: s, run: () => import("../dialogs").then((d) => d.setPrint({ size: s })), checked: S.wb.sheet.print.size === s })))),
        dropButton("Print Area", "Crop", (a) => popupMenu(a, menuItems(["layout.printArea", "layout.clearPrintArea"]))),
        cmdButton("layout.setup", "big", "Page Setup")),
      group("Scale to Fit", cmdButton("layout.fitWidth", "big", "Fit Width")),
      group("Sheet Options", stack(cmdButton("view.gridlines", "small", "View gridlines"), cmdButton("layout.gridlines", "small", "Print gridlines"), cmdButton("layout.headings", "small", "Print headings"))),
      group("Print", cmdButton("layout.headerFooter", "big", "Header & Footer"), cmdButton("file.print", "big", "Print"), cmdButton("file.pdf", "big", "Export PDF")),
    ],
  },
  {
    id: "formulas",
    label: "Formulas",
    build: () => [
      group("Function Library",
        cmdButton("fn.insert", "big", "Insert Function"),
        splitButton("fn.autosum", () => menuItems(["fn.autosum", "fn.average", "fn.count", "fn.max", "fn.min"]), "small", "AutoSum"),
        stack(
          dropButton("Financial", "PoundSterling", (a) => functionMenu(a, "Financial"), "small"),
          dropButton("Logical", "GitBranch", (a) => functionMenu(a, "Logical"), "small"),
          dropButton("Text", "Type", (a) => functionMenu(a, "Text"), "small")),
        stack(
          dropButton("Date & Time", "Calendar", (a) => functionMenu(a, "Date & Time"), "small"),
          dropButton("Lookup", "Search", (a) => functionMenu(a, "Lookup"), "small"),
          dropButton("Maths", "Calculator", (a) => functionMenu(a, "Math"), "small")),
        stack(
          dropButton("Statistical", "ChartNoAxesColumn", (a) => functionMenu(a, "Statistical"), "small"),
          dropButton("Information", "Info", (a) => functionMenu(a, "Information"), "small"),
          dropButton("Data", "Table2", (a) => functionMenu(a, "Data"), "small")),
        dropButton("Engineering", "Ruler", (a) => functionMenu(a, "Engineering"))),
      group("Defined Names", cmdButton("name.manager", "big", "Name Manager"), stack(cmdButton("name.define", "small", "Define Name"))),
      group("Formula Auditing", cmdButton("data.check", "big", "Workbook Check"), cmdButton("view.formulas", "big", "Show Formulas")),
      group("Calculation", cmdButton("fn.recalc", "big", "Calculate Now")),
      group("AI", cmdButton("ai.formula", "big", "Write Formula"), cmdButton("ai.explain", "big", "Explain Formula")),
    ],
  },
  {
    id: "data",
    label: "Data",
    build: () => [
      group("Get Data", cmdButton("file.importCsv", "big", "From Text/CSV")),
      group("Sort & Filter",
        stack(cmdButton("data.sortAsc", "tiny"), cmdButton("data.sortDesc", "tiny")),
        cmdButton("data.sort", "big", "Sort"), cmdButton("data.filter", "big", "Filter"), stack(cmdButton("data.clearFilter", "small", "Clear"))),
      group("Data Tools", cmdButton("data.validation", "big", "Data Validation"), cmdButton("data.textToCols", "big", "Text to Columns"), cmdButton("data.removeDup", "big", "Remove Duplicates"), cmdButton("edit.series", "big", "Fill Series")),
      group("What-If", cmdButton("data.goalSeek", "big", "Goal Seek"), cmdButton("ins.pivot", "big", "PivotTable")),
      group("AI", cmdButton("ai.analyse", "big", "Analyse Data"), cmdButton("ai.clean", "big", "Clean Up")),
    ],
  },
  {
    id: "review",
    label: "Review",
    build: () => [
      group("Notes", cmdButton("rev.note", "big", "New Note"), stack(cmdButton("rev.deleteNote", "small", "Delete"), cmdButton("rev.prevNote", "small", "Previous"), cmdButton("rev.nextNote", "small", "Next"))),
      group("Proofing", cmdButton("data.check", "big", "Workbook Check"), cmdButton("rev.stats", "big", "Workbook Statistics")),
      group("History", cmdButton("file.history", "big", "Version History")),
    ],
  },
  {
    id: "view",
    label: "View",
    build: () => [
      group("Show", stack(cmdButton("view.gridlines", "small", "Gridlines"), cmdButton("view.headings", "small", "Headings"), cmdButton("view.formulaBar", "small", "Formula Bar"))),
      group("Zoom", cmdButton("view.zoom100", "big", "100%"), cmdButton("view.zoomSel", "big", "Zoom to Selection"), stack(cmdButton("view.zoomIn"), cmdButton("view.zoomOut"))),
      group("Window", dropButton("Freeze Panes", "Snowflake", (a) => popupMenu(a, menuItems(["view.freeze", "view.freezeRow", "view.freezeCol", "view.unfreeze"]))), cmdButton("view.fullscreen", "big", "Full Screen")),
      group("Appearance", cmdButton("view.dark", "big", "Dark Mode")),
      group("Commands", cmdButton("view.palette", "big", "Command Palette"), cmdButton("help.shortcuts", "big", "Shortcuts"), cmdButton("help.updates", "big", "Check for Updates")),
    ],
  },
  {
    id: "ai",
    label: "AI",
    build: () => [
      group("Assistant", cmdButton("ai.pane", "big", "AI Assistant")),
      group("Formulas", cmdButton("ai.formula", "big", "Write Formula"), cmdButton("ai.explain", "big", "Explain Formula")),
      group("Data", cmdButton("ai.analyse", "big", "Analyse"), cmdButton("ai.clean", "big", "Clean Up"), cmdButton("ai.generate", "big", "Create Table")),
      group("Charts", cmdButton("ai.chart", "big", "Suggest Chart")),
      group("Settings", cmdButton("ai.settings", "big", "AI Settings")),
    ],
  },
];

// ---------- build & update ----------

let activeTab = "home";
const panels = new Map<string, HTMLElement>();

export function buildRibbon(container: HTMLElement, onFile: () => void) {
  const tabsBar = h("div", { class: "rb-tabs", role: "tablist" });
  tabsBar.append(h("button", { class: "rb-tab file-tab", onclick: onFile }, "File"));
  for (const t of TABS) tabsBar.append(h("button", { class: `rb-tab${t.contextual ? " contextual" : ""}`, role: "tab", "data-tab": t.id, onclick: () => selectTab(t.id) }, t.label));
  tabsBar.append(h("span", { class: "flex" }),
    h("button", { class: "rb-collapse", title: "Collapse the ribbon", onclick: () => { document.body.classList.toggle("ribbon-collapsed"); S.refresh(); } }, icon("ChevronUp", 14)));
  const body = h("div", { class: "rb-body" });
  for (const t of TABS) {
    const p = h("div", { class: "rb-panel", "data-panel": t.id, role: "tabpanel" }, ...t.build());
    panels.set(t.id, p);
    body.append(p);
  }
  container.append(tabsBar, body);
  // The mouse wheel scrolls a ribbon that is wider than the window.
  body.addEventListener("wheel", (e) => {
    const p = body.querySelector<HTMLElement>(".rb-panel.active");
    if (p && p.scrollWidth > p.clientWidth && !(e.target as HTMLElement).closest("select")) {
      p.scrollLeft += e.deltaY || e.deltaX;
      e.preventDefault();
    }
  }, { passive: false });
  selectTab("home");
  // Clicking outside a peeked ribbon closes it.
  document.addEventListener("mousedown", (e) => {
    if (document.body.classList.contains("ribbon-peek") && !(e.target as HTMLElement).closest(".ribbon, .popup")) document.body.classList.remove("ribbon-peek");
  });
}

export function selectTab(id: string) {
  const body = document.body;
  if (MOBILE) {
    // On phones the ribbon sits at the bottom; tapping the open tab folds it away to give the grid more room.
    if (id === activeTab && panels.get(id)?.classList.contains("active") && !body.classList.contains("ribbon-collapsed")) {
      body.classList.add("ribbon-collapsed");
      S.refresh();
      return;
    }
    if (body.classList.contains("ribbon-collapsed")) {
      body.classList.remove("ribbon-collapsed");
      S.refresh();
    }
  }
  activeTab = id;
  body.classList.remove("ribbon-peek");
  if (!MOBILE && body.classList.contains("ribbon-collapsed")) body.classList.add("ribbon-peek");
  document.querySelectorAll<HTMLElement>(".rb-tab[data-tab]").forEach((b) => b.classList.toggle("active", b.dataset.tab === id));
  panels.forEach((p, k) => p.classList.toggle("active", k === id));
}

export function updateRibbon() {
  document.querySelectorAll<HTMLElement>("[data-cmd]").forEach((el) => {
    const c = COMMANDS.get(el.dataset.cmd!);
    if (!c) return;
    el.classList.toggle("active", !!c.active?.());
    if (c.enabled) (el as HTMLButtonElement).disabled = !c.enabled();
  });
  for (const t of TABS) {
    if (!t.contextual) continue;
    const show = t.contextual();
    const tabBtn = document.querySelector<HTMLElement>(`.rb-tab[data-tab="${t.id}"]`)!;
    tabBtn.style.display = show ? "" : "none";
    if (!show && activeTab === t.id) selectTab("home");
  }
  const st = ops.activeStyle();
  const fam = document.getElementById("font-family") as HTMLInputElement | null;
  if (fam && document.activeElement !== fam) fam.value = st.font ?? S.wb.opts.defaultFont;
  const size = document.getElementById("font-size") as HTMLInputElement | null;
  if (size && document.activeElement !== size) size.value = String(st.size ?? S.wb.opts.defaultFontSize);
  const nf = document.getElementById("num-format") as HTMLSelectElement | null;
  if (nf && document.activeElement !== nf) {
    const fmt = st.numFmt ?? "General";
    const match = [...nf.options].find((o) => o.value === fmt);
    if (!match) {
      let custom = nf.querySelector<HTMLOptionElement>("option[data-custom]");
      if (!custom) {
        custom = h("option", { "data-custom": "1" }) as HTMLOptionElement;
        nf.prepend(custom);
      }
      custom.value = fmt;
      custom.textContent = "Custom";
    }
    nf.value = fmt;
  }
}
