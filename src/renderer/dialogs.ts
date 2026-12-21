// Dialogs and drop-down menus: Format Cells, Find & Replace, Go To, names, notes, links,
// page setup, sort, conditional formatting, options, about and more.
import { PROVIDERS, providerById, type ModelInfo } from "../shared/providers";
import type { PaperSize } from "../shared/types";
import { MAX_COLS, MAX_ROWS, addr, colName, normRange, parseRange, quoteSheet, rangeAddr, type Range } from "./engine/address";
import { FORMAT_PRESETS, accountingFormat, currencyFormat, formatValue } from "./engine/format";
import { CATEGORIES, FUNCTION_NAMES, HELP } from "./engine/library";
import { parseFormula } from "./engine/parser";
import { isErr } from "./engine/values";
import { uid, type CellStyle, type CondRule, type SheetPrint } from "./engine/workbook";
import { CF_PRESETS } from "./features/condformat";
import { ICON_SETS, iconSvg } from "./features/icons";
import { TEMPLATES, type Template } from "./features/templates";
import { S, curRange } from "./state";
import * as ops from "./ops";
import { h, icon, openDialog, popupMenu, toast, alertBox, confirmBox } from "./ui/dom";
import { selectRange, selectCell } from "./grid/select";
import { scrollToCell } from "./grid/grid";
import { startEdit } from "./grid/editor";
import { updateProviderBadge } from "./panels/ai";
import logoLockup from "./assets/logo-lockup.png";

const closePopups = () => document.querySelectorAll(".popup").forEach((p) => p.remove());
const sheet = () => S.wb.sheet;
const field = (label: string, control: HTMLElement) => h("label", { class: "field" }, h("span", {}, label), control);
const PALETTE = [
  "#000000", "#404040", "#7f7f7f", "#bfbfbf", "#d9d9d9", "#ffffff",
  "#c00000", "#ff0000", "#ffc000", "#ffff00", "#92d050", "#00b050",
  "#00b0f0", "#0070c0", "#002060", "#7030a0", "#107c41", "#ed7d31",
  "#fde9d9", "#fff2cc", "#e2efda", "#ddebf7", "#ede7f6", "#f2f2f2",
];

// ---------- Paste special / insert & delete ----------

export function pasteSpecialMenu(anchor?: HTMLElement) {
  const a = anchor ?? document.querySelector<HTMLElement>('[data-cmd="edit.paste"]') ?? document.body;
  popupMenu(a, [
    { label: "Paste", icon: "ClipboardPaste", hint: "Ctrl+V", run: () => ops.paste("all") },
    { label: "Values", icon: "ClipboardType", hint: "Ctrl+Shift+V", run: () => ops.paste("values") },
    { label: "Formulas", icon: "Sigma", run: () => ops.paste("formulas") },
    { label: "Formatting", icon: "Paintbrush", run: () => ops.paste("formats") },
    { label: "No borders", icon: "Square", run: () => ops.paste("noBorders") },
    { label: "Column widths", icon: "MoveHorizontal", run: () => ops.paste("widths") },
    { label: "Transpose", icon: "ArrowDownUp", run: () => ops.paste("transpose") },
  ]);
}

function shiftCells(r: Range, dir: "down" | "right" | "up" | "left") {
  ops.tx(dir === "down" || dir === "right" ? "Insert Cells" : "Delete Cells", () => S.wb.shiftBlock(sheet(), r, dir));
}

export function insertDeleteMenu(kind: "insert" | "delete") {
  const r = normRange(curRange());
  const choice = h("div", { class: "radio-list" },
    ...(kind === "insert"
      ? [["right", "Shift cells right"], ["down", "Shift cells down"], ["row", "Entire row"], ["col", "Entire column"]]
      : [["left", "Shift cells left"], ["up", "Shift cells up"], ["row", "Entire row"], ["col", "Entire column"]]
    ).map(([v, l], i) => h("label", { class: "check" }, h("input", { type: "radio", name: "insdel", value: v, checked: i === 1 }), ` ${l}`)));
  openDialog(kind === "insert" ? "Insert" : "Delete", choice, [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 280 }).result.then((v) => {
    if (v !== "ok") return;
    const pick = (choice.querySelector("input:checked") as HTMLInputElement).value;
    if (pick === "row") kind === "insert" ? ops.insertRowsOrCols("row") : ops.deleteRowsOrCols("row");
    else if (pick === "col") kind === "insert" ? ops.insertRowsOrCols("col") : ops.deleteRowsOrCols("col");
    else shiftCells(r, pick as "down" | "right" | "up" | "left");
  });
}

export async function sizePrompt(axis: "row" | "col") {
  const a = S.sel.active;
  const sh = sheet();
  const cur = axis === "row" ? sh.rowHeights.get(a.row) ?? sh.defaultRowHeight : sh.colWidths.get(a.col) ?? sh.defaultColWidth;
  // Excel measures rows in points and columns in characters; show both with pixels.
  const toUnit = (px: number) => (axis === "row" ? Math.round(px * 0.75 * 100) / 100 : Math.round(((px - 5) / 7) * 100) / 100);
  const fromUnit = (u: number) => (axis === "row" ? u / 0.75 : u * 7 + 5);
  const input = h("input", { class: "input", type: "number", min: "0", step: "0.25", value: String(toUnit(cur)) }) as HTMLInputElement;
  const d = openDialog(axis === "row" ? "Row Height" : "Column Width", [field(axis === "row" ? "Row height (points)" : "Column width (characters)", input)],
    [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 300 });
  setTimeout(() => input.select(), 0);
  if ((await d.result) !== "ok") return;
  const u = parseFloat(input.value);
  if (!(u >= 0) || u > 409 * (axis === "row" ? 1 : 0.63)) return toast(axis === "row" ? "Enter a height between 0 and 409." : "Enter a width between 0 and 255.");
  ops.setSelectedSize(axis, Math.round(fromUnit(u)));
}

// ---------- Find & Replace ----------

let findState = { find: "", replace: "", matchCase: false, whole: false, lookIn: "values" as "values" | "formulas", all: false };

export function showFindReplace(replace: boolean) {
  const a = S.sel.active;
  const sel = S.wb.value(sheet(), a.row, a.col);
  const find = h("input", { class: "input", value: findState.find || (typeof sel === "string" && sel.length < 40 ? "" : ""), placeholder: "Find what" }) as HTMLInputElement;
  const rep = h("input", { class: "input", value: findState.replace, placeholder: "Replace with" }) as HTMLInputElement;
  const mc = h("input", { type: "checkbox", checked: findState.matchCase }) as HTMLInputElement;
  const whole = h("input", { type: "checkbox", checked: findState.whole }) as HTMLInputElement;
  const allSheets = h("input", { type: "checkbox", checked: findState.all }) as HTMLInputElement;
  const lookIn = h("select", { class: "input" }, h("option", { value: "values" }, "Values"), h("option", { value: "formulas" }, "Formulas")) as HTMLSelectElement;
  lookIn.value = findState.lookIn;
  const status = h("div", { class: "muted small" });
  const repRow = field("Replace with", rep);
  const save = () => (findState = { find: find.value, replace: rep.value, matchCase: mc.checked, whole: whole.checked, lookIn: lookIn.value as "values", all: allSheets.checked });

  const textOf = (si: number, row: number, col: number) => {
    const sh = S.wb.sheets[si];
    const c = S.wb.getCell(sh, row, col);
    if (!c) return "";
    if (findState.lookIn === "formulas" && c.f) return "=" + c.f;
    const v = S.wb.value(sh, row, col);
    return v === null ? "" : formatValue(v, c.s?.numFmt).text;
  };
  const matches = (text: string) => {
    if (!findState.find) return false;
    const t = findState.matchCase ? text : text.toLowerCase();
    const q = findState.matchCase ? findState.find : findState.find.toLowerCase();
    if (findState.whole) return t === q;
    // Excel's wildcards: * and ?
    if (/[*?]/.test(q)) {
      const re = new RegExp(q.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, "."), findState.matchCase ? "" : "i");
      return re.test(text);
    }
    return t.includes(q);
  };
  const allMatches = () => {
    const out: { si: number; row: number; col: number }[] = [];
    const sheets = findState.all ? S.wb.sheets.map((_, i) => i) : [S.wb.active];
    for (const si of sheets) {
      const keys = [...S.wb.sheets[si].cells.keys()].sort((x, y) => x - y);
      for (const k of keys) {
        const row = Math.floor(k / MAX_COLS), col = k % MAX_COLS;
        if (matches(textOf(si, row, col))) out.push({ si, row, col });
      }
    }
    return out;
  };
  const goTo = (m: { si: number; row: number; col: number }) => {
    if (m.si !== S.wb.active) import("./bookops").then((b) => { b.activateSheet(m.si); selectCell(m.row, m.col); scrollToCell(m.row, m.col); });
    else {
      selectCell(m.row, m.col);
      scrollToCell(m.row, m.col);
    }
  };
  const findNext = () => {
    save();
    const list = allMatches();
    if (!list.length) {
      status.textContent = `Can't find "${findState.find}".`;
      return;
    }
    const cur = S.sel.active;
    const pos = (m: { si: number; row: number; col: number }) => m.si * 1e12 + m.row * MAX_COLS + m.col;
    const here = S.wb.active * 1e12 + cur.row * MAX_COLS + cur.col;
    const next = list.find((m) => pos(m) > here) ?? list[0];
    goTo(next);
    status.textContent = `${list.length} match${list.length === 1 ? "" : "es"}`;
  };
  const replaceText = (text: string) => {
    const q = findState.find.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".");
    return text.replace(new RegExp(findState.whole ? `^${q}$` : q, findState.matchCase ? "g" : "gi"), () => findState.replace);
  };
  const replaceAt = (m: { si: number; row: number; col: number }) => {
    const sh = S.wb.sheets[m.si];
    const c = S.wb.getCell(sh, m.row, m.col);
    if (c?.f && findState.lookIn === "formulas") {
      S.wb.patchCell(sh, m.row, m.col, { f: replaceText("=" + c.f).replace(/^=/, "") });
    } else if (c && !c.f) {
      const v = typeof c.v === "string" ? c.v : textOf(m.si, m.row, m.col);
      const next = replaceText(v);
      const parsed = typeof c.v === "string" ? { value: next } : { value: Number.isFinite(+next) && next.trim() !== "" ? +next : next };
      S.wb.patchCell(sh, m.row, m.col, { v: parsed.value });
    }
  };
  const replaceOne = () => {
    save();
    const a = S.sel.active;
    const m = { si: S.wb.active, row: a.row, col: a.col };
    if (matches(textOf(m.si, m.row, m.col))) ops.tx("Replace", () => replaceAt(m));
    findNext();
  };
  const replaceAll = () => {
    save();
    const list = allMatches();
    if (!list.length) {
      status.textContent = `Can't find "${findState.find}".`;
      return;
    }
    ops.tx("Replace All", () => list.forEach(replaceAt));
    status.textContent = `All done. ${list.length} replacement${list.length === 1 ? "" : "s"} made.`;
  };
  const findAll = () => {
    save();
    const list = allMatches();
    results.innerHTML = "";
    status.textContent = `${list.length} cell${list.length === 1 ? "" : "s"} found`;
    for (const m of list.slice(0, 500)) {
      results.append(h("button", { class: "find-row", onclick: () => goTo(m) },
        h("span", {}, S.wb.sheets[m.si].name), h("span", {}, addr(m.row, m.col)), h("span", { class: "find-val" }, textOf(m.si, m.row, m.col))));
    }
  };
  const results = h("div", { class: "find-results" });
  const modeTabs = h("div", { class: "seg" },
    h("button", { class: "seg-btn" + (!replace ? " active" : ""), onclick: () => setMode(false) }, "Find"),
    h("button", { class: "seg-btn" + (replace ? " active" : ""), onclick: () => setMode(true) }, "Replace"));
  const btnRow = h("div", { class: "row gap wrap" });
  const setMode = (r: boolean) => {
    replace = r;
    modeTabs.querySelectorAll(".seg-btn").forEach((b, i) => b.classList.toggle("active", (i === 1) === r));
    repRow.style.display = r ? "" : "none";
    btnRow.innerHTML = "";
    if (r) btnRow.append(h("button", { class: "btn", onclick: replaceAll }, "Replace All"), h("button", { class: "btn", onclick: replaceOne }, "Replace"));
    btnRow.append(h("button", { class: "btn", onclick: findAll }, "Find All"), h("button", { class: "btn primary", onclick: findNext }, "Find Next"));
  };
  setMode(replace);
  find.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      e.stopPropagation();
      findNext();
    }
  });
  openDialog("Find and Replace", [
    modeTabs, field("Find what", find), repRow,
    h("div", { class: "row gap wrap" }, h("label", { class: "check" }, mc, " Match case"), h("label", { class: "check" }, whole, " Match entire cell"), h("label", { class: "check" }, allSheets, " Whole workbook")),
    h("div", { class: "row gap" }, h("span", { class: "muted small" }, "Look in"), lookIn),
    btnRow, status, results,
  ], [], { width: 520 });
  setTimeout(() => find.select(), 0);
}

// ---------- Go To ----------

export function showGoTo() {
  const input = h("input", { class: "input", placeholder: "e.g. B12, A1:D20, Sheet2!C5 or a name" }) as HTMLInputElement;
  const names = h("div", { class: "goto-list" }, ...[...S.wb.names.keys()].sort().map((n) => h("button", { class: "find-row", onclick: () => (input.value = n), ondblclick: () => { d.close("ok"); go(); } }, h("span", {}, n), h("span", { class: "muted" }, S.wb.names.get(n)!))));
  const go = () => import("./grid/editor").then((m) => m.goToText(input.value));
  const special = (kind: "blanks" | "formulas" | "constants" | "notes" | "errors") => {
    d.close("special");
    const sh = sheet();
    const used = S.wb.used(sh);
    const sel = normRange(curRange());
    const area = sel.r1 === sel.r2 && sel.c1 === sel.c2 ? { r1: 0, c1: 0, r2: Math.max(0, used.rows - 1), c2: Math.max(0, used.cols - 1) } : sel;
    const out: Range[] = [];
    for (let r = area.r1; r <= Math.min(area.r2, used.rows - 1); r++) {
      for (let c = area.c1; c <= Math.min(area.c2, used.cols - 1); c++) {
        const cell = S.wb.getCell(sh, r, c);
        const v = S.wb.value(sh, r, c);
        const ok = kind === "blanks" ? v === null || v === "" : kind === "formulas" ? !!cell?.f : kind === "constants" ? cell?.v !== undefined && !cell.f : kind === "notes" ? !!cell?.note : isErr(v);
        if (ok) out.push({ r1: r, c1: c, r2: r, c2: c });
      }
    }
    if (!out.length) return toast("No cells were found.");
    S.sel = { active: { row: out[0].r1, col: out[0].c1 }, ranges: out.slice(0, 5000) };
    scrollToCell(out[0].r1, out[0].c1);
    S.refresh();
    toast(`${out.length} cell${out.length === 1 ? "" : "s"} selected`);
  };
  const d = openDialog("Go To", [
    field("Reference", input),
    names.childElementCount ? h("div", { class: "pane-sub" }, "Names") : null,
    names,
    h("div", { class: "pane-sub" }, "Go To Special"),
    h("div", { class: "row gap wrap" },
      ...([["blanks", "Blanks"], ["constants", "Constants"], ["formulas", "Formulas"], ["errors", "Errors"], ["notes", "Notes"]] as const).map(([k, l]) => h("button", { class: "chip", onclick: () => special(k) }, l))),
  ].filter(Boolean) as HTMLElement[], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 400 });
  d.result.then((v) => { if (v === "ok") go(); });
}

// ---------- Fill series ----------

export function showSeries() {
  const r = normRange(curRange());
  const a = S.sel.active;
  const start = S.wb.value(sheet(), r.r1, r.c1);
  const dir = h("select", { class: "input" }, h("option", { value: "cols" }, "Columns (down)"), h("option", { value: "rows" }, "Rows (across)")) as HTMLSelectElement;
  dir.value = r.c2 - r.c1 > r.r2 - r.r1 ? "rows" : "cols";
  const type = h("select", { class: "input" }, h("option", { value: "linear" }, "Linear"), h("option", { value: "growth" }, "Growth"), h("option", { value: "date" }, "Date (days)"), h("option", { value: "weekday" }, "Weekdays"), h("option", { value: "month" }, "Months")) as HTMLSelectElement;
  const step = h("input", { class: "input", type: "number", value: "1" }) as HTMLInputElement;
  const stop = h("input", { class: "input", type: "number", placeholder: "Optional" }) as HTMLInputElement;
  openDialog("Series", [
    h("div", { class: "grid2" }, field("Series in", dir), field("Type", type), field("Step value", step), field("Stop value", stop)),
    h("p", { class: "muted small" }, "Starts from the first selected cell and fills the selection (or until the stop value)."),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 380 }).result.then((v) => {
    if (v !== "ok") return;
    const s0 = typeof start === "number" ? start : 1;
    const st = parseFloat(step.value) || 1;
    const lim = stop.value.trim() === "" ? null : parseFloat(stop.value);
    const across = dir.value === "rows";
    const count = across ? Math.max(r.c2 - r.c1 + 1, lim !== null ? 100000 : 1) : Math.max(r.r2 - r.r1 + 1, lim !== null ? 100000 : 1);
    const max = lim !== null ? 10000 : count;
    const fmt = S.wb.getCell(sheet(), r.r1, r.c1)?.s?.numFmt ?? (type.value === "linear" || type.value === "growth" ? undefined : "dd/mm/yyyy");
    ops.tx("Series", () => {
      let val = s0;
      for (let i = 0; i < Math.min(count, max); i++) {
        if (lim !== null && ((st > 0 && val > lim) || (st < 0 && val < lim))) break;
        const row = across ? r.r1 : r.r1 + i;
        const col = across ? r.c1 + i : r.c1;
        if (!across && lim === null && row > r.r2) break;
        if (across && lim === null && col > r.c2) break;
        S.wb.setContent(sheet(), row, col, val, undefined, fmt);
        if (type.value === "growth") val *= st;
        else if (type.value === "weekday") {
          val += st;
          // Serial % 7: 0 is Saturday and 1 is Sunday.
          while ([0, 1].includes(((Math.floor(val) % 7) + 7) % 7)) val += Math.sign(st) || 1;
        } else if (type.value === "month") {
          const d = new Date(Date.UTC(1899, 11, 30) + val * 86400000);
          d.setUTCMonth(d.getUTCMonth() + st);
          val = Math.round((d.getTime() - Date.UTC(1899, 11, 30)) / 86400000);
        } else val += st;
      }
    });
    void a;
  });
}

// ---------- Format Cells ----------

export function showFormatCells(tab: "number" | "alignment" | "font" | "border" | "fill" = "number") {
  const st0 = ops.activeStyle();
  const draft: CellStyle = { ...st0 };
  const sym = S.settings.currencySymbol || "£";
  const a = S.sel.active;
  const sample = S.wb.value(sheet(), a.row, a.col);
  const sampleV = sample === null || sample === "" ? 1234.5678 : sample;

  // Number
  const cats: [string, string, string[]][] = [
    ["General", "General", ["General"]],
    ["Number", "#,##0.00", ["0", "0.00", "#,##0", "#,##0.00", "#,##0.00;[Red]-#,##0.00", "#,##0.00;(#,##0.00)"]],
    ["Currency", currencyFormat(sym), [currencyFormat(sym, 0), currencyFormat(sym), `"${sym}"#,##0.00;[Red]-"${sym}"#,##0.00`, '"€"#,##0.00', '"$"#,##0.00']],
    ["Accounting", accountingFormat(sym), [accountingFormat(sym), '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-']],
    ["Date", "dd/mm/yyyy", ["dd/mm/yyyy", "d/m/yy", "d mmm yyyy", "d mmmm yyyy", "dddd, d mmmm yyyy", "mmm-yy", "yyyy-mm-dd", "dd/mm/yyyy hh:mm"]],
    ["Time", "hh:mm", ["hh:mm", "hh:mm:ss", "h:mm AM/PM", "[h]:mm", "mm:ss.0"]],
    ["Percentage", "0.00%", ["0%", "0.0%", "0.00%"]],
    ["Fraction", "# ?/?", ["# ?/?", "# ??/??", "# ?/4", "# ?/8"]],
    ["Scientific", "0.00E+00", ["0.00E+00", "0.0E+0"]],
    ["Text", "@", ["@"]],
    ["Custom", st0.numFmt ?? "General", []],
  ];
  const code = h("input", { class: "input", value: st0.numFmt ?? "General" }) as HTMLInputElement;
  const preview = h("div", { class: "fmt-preview" });
  const list = h("div", { class: "fmt-list" });
  const catList = h("div", { class: "fmt-cats" });
  const updatePreview = () => {
    const f = code.value.trim();
    const out = formatValue(typeof sampleV === "string" && f !== "@" ? sampleV : sampleV, f === "General" ? undefined : f);
    preview.textContent = out.text || " ";
    preview.style.color = out.color ?? "";
    draft.numFmt = f === "General" || !f ? undefined : f;
  };
  const showCat = (i: number) => {
    catList.querySelectorAll(".fmt-cat").forEach((b, j) => b.classList.toggle("active", i === j));
    list.innerHTML = "";
    const codes = cats[i][0] === "Custom" ? [...new Set([st0.numFmt ?? "General", ...cats.flatMap((c) => c[2]), "0.000", '#,##0" kg"', '0" days"', "@\" (text)\""])] : cats[i][2];
    for (const c of codes) {
      list.append(h("button", { class: "fmt-item" + (c === code.value ? " active" : ""), onclick: () => { code.value = c; list.querySelectorAll(".fmt-item").forEach((b) => b.classList.toggle("active", b.textContent!.startsWith(c))); updatePreview(); } },
        h("span", {}, formatValue(typeof sampleV === "number" ? sampleV : 1234.5678, c === "General" ? undefined : c).text), h("span", { class: "muted small" }, c)));
    }
  };
  cats.forEach(([name, def], i) => catList.append(h("button", { class: "fmt-cat", onclick: () => { if (name !== "Custom") code.value = def; showCat(i); updatePreview(); } }, name)));
  code.addEventListener("input", updatePreview);
  const curCat = Math.max(0, cats.findIndex((c) => c[2].includes(st0.numFmt ?? "General")));
  const numberPane = h("div", { class: "fmt-pane" }, h("div", { class: "fmt-number" }, catList, h("div", { class: "fmt-right" }, h("div", { class: "pane-sub" }, "Sample"), preview, field("Format code", code), list)));
  showCat(st0.numFmt && curCat === 0 ? cats.length - 1 : curCat);
  updatePreview();

  // Alignment
  const sel = (opts: [string, string][], v: string | undefined, on: (v: string) => void) => {
    const s = h("select", { class: "input" }, ...opts.map(([val, label]) => h("option", { value: val, selected: val === (v ?? "") }, label))) as HTMLSelectElement;
    s.addEventListener("change", () => on(s.value));
    return s;
  };
  const chk = (label: string, v: boolean | undefined, on: (v: boolean) => void) => {
    const c = h("input", { type: "checkbox", checked: !!v }) as HTMLInputElement;
    c.addEventListener("change", () => on(c.checked));
    return h("label", { class: "check" }, c, ` ${label}`);
  };
  const indentIn = h("input", { class: "input", type: "number", min: "0", max: "15", value: String(st0.indent ?? 0) }) as HTMLInputElement;
  indentIn.addEventListener("input", () => (draft.indent = +indentIn.value || undefined));
  const alignPane = h("div", { class: "fmt-pane" },
    h("div", { class: "grid2" },
      field("Horizontal", sel([["", "General"], ["left", "Left"], ["center", "Centre"], ["right", "Right"]], st0.align, (v) => (draft.align = (v || undefined) as CellStyle["align"]))),
      field("Vertical", sel([["bottom", "Bottom"], ["middle", "Centre"], ["top", "Top"]], st0.valign ?? "bottom", (v) => (draft.valign = v === "bottom" ? undefined : (v as CellStyle["valign"])))),
      field("Indent", indentIn)),
    chk("Wrap text", st0.wrap, (v) => (draft.wrap = v || undefined)),
    chk("Merge cells", !!S.wb.mergeAt(sheet(), a.row, a.col), (v) => (mergeWanted = v)));
  let mergeWanted: boolean | null = null;

  // Font
  const fontIn = h("input", { class: "input", value: st0.font ?? S.wb.opts.defaultFont, list: "fc-fonts" }) as HTMLInputElement;
  const fonts = h("datalist", { id: "fc-fonts" }, ...["Aptos Narrow", "Aptos", "Calibri", "Arial", "Cambria", "Consolas", "Courier New", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Verdana"].map((f) => h("option", { value: f })));
  fontIn.addEventListener("input", () => (draft.font = fontIn.value.trim() && fontIn.value.trim() !== S.wb.opts.defaultFont ? fontIn.value.trim() : undefined));
  const sizeIn = h("input", { class: "input", type: "number", min: "1", max: "409", step: "0.5", value: String(st0.size ?? S.wb.opts.defaultFontSize) }) as HTMLInputElement;
  sizeIn.addEventListener("input", () => (draft.size = +sizeIn.value && +sizeIn.value !== S.wb.opts.defaultFontSize ? +sizeIn.value : undefined));
  const colorIn = h("input", { type: "color", value: st0.color ?? "#000000" }) as HTMLInputElement;
  colorIn.addEventListener("input", () => (draft.color = colorIn.value === "#000000" ? undefined : colorIn.value));
  const fontPane = h("div", { class: "fmt-pane" }, fonts,
    h("div", { class: "grid2" }, field("Font", fontIn), field("Size", sizeIn)),
    h("div", { class: "row gap wrap" },
      chk("Bold", st0.bold, (v) => (draft.bold = v || undefined)), chk("Italic", st0.italic, (v) => (draft.italic = v || undefined)),
      chk("Underline", st0.underline, (v) => (draft.underline = v || undefined)), chk("Strikethrough", st0.strike, (v) => (draft.strike = v || undefined))),
    h("label", { class: "check" }, "Colour ", colorIn));

  // Border
  let borderPreset: ops.BorderPreset | null = null;
  let borderColor = "#000000";
  const bc = h("input", { type: "color", value: "#000000" }) as HTMLInputElement;
  bc.addEventListener("input", () => (borderColor = bc.value));
  const borderPane = h("div", { class: "fmt-pane" },
    h("div", { class: "border-grid" }, ...([
      ["none", "None", "SquareDashed"], ["outside", "Outline", "Square"], ["inside", "Inside", "Grid2x2"], ["all", "All", "Grid2x2"],
      ["top", "Top", "PanelTop"], ["bottom", "Bottom", "PanelBottom"], ["left", "Left", "PanelLeft"], ["right", "Right", "PanelRight"],
      ["thickOutside", "Thick outline", "Square"], ["thickBottom", "Thick bottom", "PanelBottom"], ["doubleBottom", "Double bottom", "PanelBottomDashed"],
    ] as const).map(([p, l, ic]) => h("button", { class: "chip", onclick: (e: MouseEvent) => { borderPreset = p; borderPane.querySelectorAll(".chip").forEach((c) => c.classList.remove("active")); (e.currentTarget as HTMLElement).classList.add("active"); } }, icon(ic, 14), l))),
    h("label", { class: "check" }, "Line colour ", bc),
    h("p", { class: "muted small" }, "Applied to the selected cells when you press OK."));

  // Fill
  const swatches = h("div", { class: "swatches" }, h("button", { class: "swatch none", title: "No fill", onclick: () => setFill(undefined) }),
    ...PALETTE.map((c) => h("button", { class: "swatch", style: `background:${c}`, title: c, onclick: () => setFill(c) })));
  const fillPrev = h("div", { class: "fill-preview" });
  const fillIn = h("input", { type: "color", value: st0.fill ?? "#ffffff" }) as HTMLInputElement;
  const setFill = (c: string | undefined) => {
    draft.fill = c;
    fillPrev.style.background = c ?? "transparent";
    fillPrev.textContent = c ? "" : "No fill";
  };
  fillIn.addEventListener("input", () => setFill(fillIn.value));
  setFill(st0.fill);
  const fillPane = h("div", { class: "fmt-pane" }, swatches, h("label", { class: "check" }, "More colours ", fillIn), h("div", { class: "pane-sub" }, "Sample"), fillPrev);

  const panes: Record<string, HTMLElement> = { number: numberPane, alignment: alignPane, font: fontPane, border: borderPane, fill: fillPane };
  const tabs = h("div", { class: "seg" }, ...Object.keys(panes).map((k) => h("button", { class: "seg-btn", "data-tab": k, onclick: () => showTab(k) }, k[0].toUpperCase() + k.slice(1))));
  const showTab = (k: string) => {
    tabs.querySelectorAll<HTMLElement>(".seg-btn").forEach((b) => b.classList.toggle("active", b.dataset.tab === k));
    Object.entries(panes).forEach(([kk, p]) => (p.style.display = kk === k ? "" : "none"));
  };
  showTab(tab);
  openDialog("Format Cells", [tabs, ...Object.values(panes)], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 560 }).result.then((v) => {
    if (v !== "ok") return;
    ops.tx("Format Cells", () => {
      // Only properties that changed are written, so mixed selections keep their other formatting.
      const changed: Partial<CellStyle> = {};
      for (const k of new Set([...Object.keys(draft), ...Object.keys(st0)]) as Set<keyof CellStyle>) {
        if (JSON.stringify(draft[k]) !== JSON.stringify(st0[k])) (changed as Record<string, unknown>)[k] = draft[k];
      }
      if (Object.keys(changed).length) ops.setStyle(changed, "Format Cells");
      if (borderPreset) ops.applyBorders(borderPreset, borderColor);
      if (mergeWanted !== null) ops.mergeCells(mergeWanted ? "merge" : "unmerge");
    });
  });
}

// ---------- Table styles & cell styles ----------

const TABLE_STYLES: { name: string; head: string; band: string; text?: string }[] = [
  { name: "Green", head: "#107c41", band: "#e2efda" },
  { name: "Blue", head: "#2f5597", band: "#ddebf7" },
  { name: "Orange", head: "#c55a11", band: "#fce4d6" },
  { name: "Grey", head: "#595959", band: "#ededed" },
  { name: "Gold", head: "#bf8f00", band: "#fff2cc" },
  { name: "Purple", head: "#7030a0", band: "#ede7f6" },
  { name: "Teal", head: "#0f766e", band: "#ccfbf1" },
  { name: "Red", head: "#c00000", band: "#fde9d9" },
];

export function formatAsTableMenu(anchor?: HTMLElement) {
  const grid = h("div", { class: "table-styles" }, ...TABLE_STYLES.map((t) => h("button", { class: "table-style", title: t.name, onclick: () => { closePopups(); formatAsTable(t); } },
    ...[0, 1, 2, 3].map((r) => h("div", { class: "ts-row", style: `background:${r === 0 ? t.head : r % 2 ? t.band : "#fff"}` })))));
  popupMenu(anchor ?? document.body, [h("div", { class: "popup-title" }, "Table styles"), grid], { className: "wide" });
}

function formatAsTable(t: (typeof TABLE_STYLES)[number]) {
  const r = ops.dataRange();
  if (!r) return toast("Select a cell in your data first.");
  const sh = sheet();
  const thin = { style: "thin" as const, color: t.head };
  ops.tx("Format as Table", () => {
    S.wb.styleRange(sh, r, (s, row) => {
      const i = row - r.r1;
      const base: CellStyle = { ...s, border: { ...s.border, bottom: row === r.r2 ? thin : { style: "thin", color: "#d9d9d9" } } };
      if (i === 0) return { ...base, bold: true, color: "#ffffff", fill: t.head };
      return { ...base, fill: i % 2 ? t.band : undefined, color: s.color === "#ffffff" ? undefined : s.color };
    });
    if (!sh.filter) sh.filter = { range: { ...r }, hidden: {} };
  });
  ops.autofitCols(Array.from({ length: r.c2 - r.c1 + 1 }, (_, i) => r.c1 + i));
  selectRange(r, S.sel.active);
}

const CELL_STYLES: { name: string; style: CellStyle }[] = [
  { name: "Normal", style: {} },
  { name: "Good", style: { fill: "#c6efce", color: "#006100" } },
  { name: "Bad", style: { fill: "#ffc7ce", color: "#9c0006" } },
  { name: "Neutral", style: { fill: "#ffeb9c", color: "#9c5700" } },
  { name: "Title", style: { bold: true, size: 18, color: "#1f3864" } },
  { name: "Heading 1", style: { bold: true, size: 15, color: "#1f3864", border: { bottom: { style: "thick", color: "#4472c4" } } } },
  { name: "Heading 2", style: { bold: true, size: 13, color: "#1f3864", border: { bottom: { style: "medium", color: "#a9c4eb" } } } },
  { name: "Total", style: { bold: true, border: { top: { style: "thin", color: "#4472c4" }, bottom: { style: "double", color: "#4472c4" } } } },
  { name: "Input", style: { fill: "#ffcc99", color: "#3f3f76", border: { top: { style: "thin", color: "#7f7f7f" }, bottom: { style: "thin", color: "#7f7f7f" }, left: { style: "thin", color: "#7f7f7f" }, right: { style: "thin", color: "#7f7f7f" } } } },
  { name: "Output", style: { bold: true, fill: "#f2f2f2", color: "#3f3f3f" } },
  { name: "Note", style: { fill: "#ffffcc", border: { top: { style: "thin", color: "#b2b2b2" }, bottom: { style: "thin", color: "#b2b2b2" }, left: { style: "thin", color: "#b2b2b2" }, right: { style: "thin", color: "#b2b2b2" } } } },
  { name: "Accent", style: { fill: "#107c41", color: "#ffffff" } },
];

export function cellStylesMenu(anchor?: HTMLElement) {
  const grid = h("div", { class: "cell-styles" }, ...CELL_STYLES.map((c) => {
    const s = c.style;
    const css = `background:${s.fill ?? "var(--input)"};color:${s.color ?? "inherit"};font-weight:${s.bold ? 700 : 400};${s.border?.bottom ? `border-bottom:2px solid ${s.border.bottom.color}` : ""}`;
    return h("button", { class: "cell-style", style: css, onclick: () => {
      closePopups();
      ops.applyStyle(`Cell Style: ${c.name}`, (cur) => (c.name === "Normal" ? { numFmt: cur.numFmt } : { ...cur, ...c.style }));
    } }, c.name);
  }));
  popupMenu(anchor ?? document.body, [h("div", { class: "popup-title" }, "Cell styles"), grid], { className: "wide" });
}

// ---------- Insert Function ----------

export function showInsertFunction(initialQuery = "") {
  const search = h("input", { class: "input", placeholder: "Search for a function, e.g. average or lookup", value: initialQuery }) as HTMLInputElement;
  const cat = h("select", { class: "input" }, h("option", { value: "" }, "All"), h("option", { value: "*recent" }, "Most used"), ...Object.keys(CATEGORIES).sort().map((c) => h("option", { value: c }, c))) as HTMLSelectElement;
  const list = h("div", { class: "fn-list" });
  const help = h("div", { class: "fn-help" });
  let chosen = "";
  const COMMON = ["SUM", "AVERAGE", "IF", "COUNT", "MAX", "MIN", "VLOOKUP", "XLOOKUP", "SUMIF", "COUNTIF", "ROUND", "TODAY", "CONCAT", "IFERROR", "INDEX", "MATCH"];
  const render = () => {
    const q = search.value.trim().toLowerCase();
    const names = cat.value === "*recent" ? COMMON : cat.value ? CATEGORIES[cat.value] ?? [] : FUNCTION_NAMES;
    const shown = names.filter((n) => !q || n.toLowerCase().includes(q) || (HELP[n]?.[1] ?? "").toLowerCase().includes(q))
      .sort((a, b) => (+!a.toLowerCase().startsWith(q) - +!b.toLowerCase().startsWith(q)) || a.localeCompare(b));
    list.innerHTML = "";
    for (const n of shown) {
      list.append(h("button", { class: "fn-item" + (n === chosen ? " active" : ""), onclick: () => pick(n), ondblclick: () => { pick(n); d.close("ok"); insert(); } }, n));
    }
    if (!shown.length) list.append(h("div", { class: "muted", style: "padding:8px" }, "No functions match."));
    if (!shown.includes(chosen)) pick(shown[0] ?? "");
  };
  const pick = (n: string) => {
    chosen = n;
    list.querySelectorAll(".fn-item").forEach((b) => b.classList.toggle("active", b.textContent === n));
    help.innerHTML = "";
    if (n) help.append(h("div", { class: "fn-syntax" }, HELP[n]?.[0] ?? `${n}()`), h("div", {}, HELP[n]?.[1] ?? ""));
  };
  const insert = () => {
    if (!chosen) return;
    startEdit(`=${chosen}(`, "enter");
  };
  search.addEventListener("input", render);
  cat.addEventListener("change", render);
  render();
  const d = openDialog("Insert Function", [h("div", { class: "row gap" }, search, cat), list, help], [{ label: "Cancel", value: "cancel" }, { label: "Insert", value: "ok", primary: true }], { width: 520 });
  d.result.then((v) => v === "ok" && insert());
}

// ---------- Names ----------

const NAME_RE = /^[A-Za-z_\\][A-Za-z0-9_.\\]*$/;

function validName(n: string): string | null {
  if (!NAME_RE.test(n)) return "Names start with a letter or underscore and contain no spaces.";
  if (/^[A-Za-z]{1,3}\d+$/.test(n) || /^R\d*C\d*$/i.test(n)) return "A name can't look like a cell reference.";
  if (/^(TRUE|FALSE)$/i.test(n)) return "That name is reserved.";
  return null;
}

export function defineName(existing?: string) {
  const r = ops.selectedRanges()[0];
  const nameIn = h("input", { class: "input", value: existing ?? "", placeholder: "e.g. SalesTotal" }) as HTMLInputElement;
  const refIn = h("input", { class: "input", value: existing ? "=" + S.wb.names.get(existing)! : `=${quoteSheet(sheet().name)}!${rangeAddr(r).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")}` }) as HTMLInputElement;
  if (!existing) {
    const above = r.r1 > 0 ? S.wb.value(sheet(), r.r1 - 1, r.c1) : null;
    const left = r.c1 > 0 ? S.wb.value(sheet(), r.r1, r.c1 - 1) : null;
    const guess = [above, left].find((v) => typeof v === "string" && v.trim()) as string | undefined;
    if (guess) nameIn.value = guess.trim().replace(/[^A-Za-z0-9_]+/g, "_").replace(/^(\d)/, "_$1");
  }
  openDialog(existing ? "Edit Name" : "New Name", [field("Name", nameIn), field("Refers to", refIn)], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], {
    width: 400,
    onButton: (v) => {
      if (v !== "ok") return;
      const n = nameIn.value.trim();
      const e = validName(n);
      if (e) {
        toast(e);
        return false;
      }
      const up = n.toUpperCase();
      if (up !== existing?.toUpperCase() && S.wb.names.has(up)) {
        toast("That name already exists.");
        return false;
      }
      ops.tx("Define Name", () => {
        if (existing) S.wb.names.delete(existing);
        S.wb.names.set(up, refIn.value.trim().replace(/^=/, ""));
      });
      toast(`Name ${up} defined`);
    },
  });
}

export function nameManager() {
  const list = h("div", { class: "name-list" });
  const render = () => {
    list.innerHTML = "";
    if (!S.wb.names.size) list.append(h("p", { class: "muted" }, "No names yet. Select some cells and choose New to name them."));
    for (const [n, ref] of [...S.wb.names].sort()) {
      const v = S.wb.evaluate(ref, sheet());
      const val = v && typeof v === "object" && !isErr(v) ? "{…}" : isErr(v) ? v.code : String(v ?? "");
      list.append(h("div", { class: "name-row" },
        h("strong", {}, n), h("span", { class: "muted" }, "=" + ref), h("span", { class: "small" }, val),
        h("button", { class: "icon-btn", title: "Edit", onclick: () => { d.close(); defineName(n); } }, icon("Pencil", 14)),
        h("button", { class: "icon-btn", title: "Delete", onclick: () => { ops.tx("Delete Name", () => S.wb.names.delete(n)); render(); } }, icon("Trash2", 14))));
    }
  };
  render();
  const d = openDialog("Name Manager", [list], [{ label: "New…", value: "new" }, { label: "Close", value: "close", primary: true }], { width: 560 });
  d.result.then((v) => v === "new" && defineName());
}

// ---------- Notes & links ----------

export async function editNote() {
  const a = S.sel.active;
  const cur = S.wb.getCell(sheet(), a.row, a.col)?.note ?? "";
  const ta = h("textarea", { class: "ai-input", rows: 5, placeholder: "Type a note for this cell" }, cur) as HTMLTextAreaElement;
  const d = openDialog(`Note for ${addr(a.row, a.col)}`, [ta], [
    ...(cur ? [{ label: "Delete", value: "delete" }] : []),
    { label: "Cancel", value: "cancel" }, { label: "Save", value: "ok", primary: true }], { width: 380 });
  setTimeout(() => ta.focus(), 0);
  const v = await d.result;
  if (v === "ok") ops.tx("Note", () => S.wb.patchCell(sheet(), a.row, a.col, { note: ta.value.trim() || undefined }));
  else if (v === "delete") ops.tx("Delete Note", () => S.wb.patchCell(sheet(), a.row, a.col, { note: undefined }));
}

export function gotoNote(dir: 1 | -1) {
  const keys = [...sheet().cells.entries()].filter(([, c]) => c.note).map(([k]) => k).sort((x, y) => x - y);
  if (!keys.length) return toast("There are no notes on this sheet.");
  const here = S.sel.active.row * MAX_COLS + S.sel.active.col;
  const k = dir > 0 ? keys.find((x) => x > here) ?? keys[0] : [...keys].reverse().find((x) => x < here) ?? keys[keys.length - 1];
  const row = Math.floor(k / MAX_COLS), col = k % MAX_COLS;
  selectCell(row, col);
  scrollToCell(row, col);
  toast(S.wb.getCell(sheet(), row, col)!.note!, 4000);
}

export async function editLink() {
  const a = S.sel.active;
  const c = S.wb.getCell(sheet(), a.row, a.col);
  const v = S.wb.value(sheet(), a.row, a.col);
  const url = h("input", { class: "input", value: c?.link ?? "", placeholder: "https://… or mailto:… or Sheet2!A1" }) as HTMLInputElement;
  const text = h("input", { class: "input", value: v === null ? "" : String(v), placeholder: "Text to display" }) as HTMLInputElement;
  const d = openDialog("Insert Link", [field("Address", url), field("Text to display", text)], [
    ...(c?.link ? [{ label: "Remove link", value: "remove" }] : []),
    { label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 420 });
  const res = await d.result;
  if (res === "remove") return ops.tx("Remove Link", () => S.wb.patchCell(sheet(), a.row, a.col, { link: undefined, s: { ...(c?.s ?? {}), color: undefined, underline: undefined } }));
  if (res !== "ok" || !url.value.trim()) return;
  let link = url.value.trim();
  if (/^www\./i.test(link)) link = "https://" + link;
  else if (/^[^@\s]+@[^@\s]+\.[a-z]+$/i.test(link)) link = "mailto:" + link;
  ops.tx("Insert Link", () => {
    const cell = S.wb.getCell(sheet(), a.row, a.col);
    const display = text.value || url.value.trim();
    S.wb.setCell(sheet(), a.row, a.col, { ...(cell ?? {}), f: undefined, v: display, link, s: { ...(cell?.s ?? {}), color: "#0563c1", underline: true } });
  });
}

const SYMBOLS = "£€$¥¢©®™°±×÷≠≈≤≥∞√∑µπΩαβγδΔ←→↑↓↔⇒•·…–—‘’“”§¶†‰½¼¾⅓⅔¹²³✓✗★☆♥☎✉☐☑▲▼●○■□";

export function symbolMenu(anchor?: HTMLElement) {
  const grid = h("div", { class: "symbol-grid" }, ...[...SYMBOLS].map((ch) => h("button", { class: "sym", onclick: () => {
    closePopups();
    const a = S.sel.active;
    const cur = S.wb.value(sheet(), a.row, a.col);
    startEdit(cur === null ? ch : undefined, cur === null ? "enter" : "edit");
    if (cur !== null) {
      const ta = document.activeElement as HTMLTextAreaElement | null;
      if (ta && "setRangeText" in ta) {
        ta.setRangeText(ch, ta.selectionStart, ta.selectionEnd, "end");
        ta.dispatchEvent(new Event("input"));
      }
    }
  } }, ch)));
  popupMenu(anchor ?? document.body, [grid], { className: "wide" });
}

// ---------- Page setup, header & footer ----------

export function setPrint(patch: Partial<SheetPrint>) {
  ops.tx("Page Setup", () => {
    const sh = sheet();
    sh.print = { ...sh.print, ...patch, margins: { ...sh.print.margins, ...(patch.margins ?? {}) } };
    if ("area" in patch && patch.area === undefined) delete sh.print.area;
  });
}

export const MARGIN_PRESETS: { name: string; mm: SheetPrint["margins"] }[] = [
  { name: "Normal", mm: { top: 19.1, right: 17.8, bottom: 19.1, left: 17.8 } },
  { name: "Wide", mm: { top: 25.4, right: 25.4, bottom: 25.4, left: 25.4 } },
  { name: "Narrow", mm: { top: 19.1, right: 6.4, bottom: 19.1, left: 6.4 } },
];

export function showPageSetup() {
  const p = sheet().print;
  const num = (v: number) => h("input", { class: "input num", type: "number", step: "0.1", min: "0", value: String(v) }) as HTMLInputElement;
  const top = num(p.margins.top), right = num(p.margins.right), bottom = num(p.margins.bottom), left = num(p.margins.left);
  const size = h("select", { class: "input" }, ...(["A4", "A3", "A5", "Letter", "Legal"] as PaperSize[]).map((s) => h("option", { value: s, selected: s === p.size }, s))) as HTMLSelectElement;
  const orient = h("select", { class: "input" }, h("option", { value: "portrait", selected: p.orientation === "portrait" }, "Portrait"), h("option", { value: "landscape", selected: p.orientation === "landscape" }, "Landscape")) as HTMLSelectElement;
  const area = h("input", { class: "input", value: p.area ?? "", placeholder: "Whole used area" }) as HTMLInputElement;
  const grid = h("input", { type: "checkbox", checked: p.gridlines }) as HTMLInputElement;
  const heads = h("input", { type: "checkbox", checked: p.headings }) as HTMLInputElement;
  const fit = h("input", { type: "checkbox", checked: p.fitWidth }) as HTMLInputElement;
  const hdr = h("input", { class: "input", value: p.header, placeholder: "e.g. {SHEET}" }) as HTMLInputElement;
  const ftr = h("input", { class: "input", value: p.footer }) as HTMLInputElement;
  const makeDefault = h("input", { type: "checkbox" }) as HTMLInputElement;
  openDialog("Page Setup", [
    h("div", { class: "grid2" }, field("Paper size", size), field("Orientation", orient)),
    h("div", { class: "pane-sub" }, "Margins (mm)"),
    h("div", { class: "grid2" }, field("Top", top), field("Bottom", bottom), field("Left", left), field("Right", right)),
    h("div", { class: "pane-sub" }, "Sheet"),
    field("Print area", area),
    h("div", { class: "row gap wrap" }, h("label", { class: "check" }, fit, " Fit all columns on one page"), h("label", { class: "check" }, grid, " Gridlines"), h("label", { class: "check" }, heads, " Row and column headings")),
    h("div", { class: "pane-sub" }, "Header & footer"),
    h("div", { class: "grid2" }, field("Header", hdr), field("Footer", ftr)),
    h("p", { class: "muted small" }, "Use {PAGE}, {PAGES}, {SHEET}, {FILE} and {DATE}."),
    h("label", { class: "check" }, makeDefault, " Use this paper and margins for new workbooks"),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], {
    width: 480,
    onButton: (v) => {
      if (v !== "ok") return;
      const a = area.value.trim().replace(/\$/g, "");
      if (a && !parseRange(a)) {
        toast("The print area must be a range such as A1:F40.");
        return false;
      }
      const margins = { top: +top.value || 0, right: +right.value || 0, bottom: +bottom.value || 0, left: +left.value || 0 };
      setPrint({ size: size.value as PaperSize, orientation: orient.value as "portrait", margins, area: a || undefined, gridlines: grid.checked, headings: heads.checked, fitWidth: fit.checked, header: hdr.value, footer: ftr.value });
      if (makeDefault.checked) window.api.setSettings({ defaultPage: { size: size.value as PaperSize, orientation: orient.value as "portrait", margins } }).then((s) => (S.settings = s));
    },
  });
}

export function showHeaderFooter() {
  const p = sheet().print;
  const hdr = h("input", { class: "input", value: p.header, placeholder: "e.g. {SHEET}" }) as HTMLInputElement;
  const ftr = h("input", { class: "input", value: p.footer, placeholder: "e.g. Page {PAGE} of {PAGES}" }) as HTMLInputElement;
  const quick = (target: HTMLInputElement) => h("div", { class: "row gap wrap" }, ...["{PAGE}", "{PAGES}", "{SHEET}", "{FILE}", "{DATE}"].map((t) => h("button", { class: "chip", onclick: () => { target.setRangeText(t, target.selectionStart ?? target.value.length, target.selectionEnd ?? target.value.length, "end"); target.focus(); } }, t)));
  openDialog("Header & Footer", [field("Header", hdr), quick(hdr), field("Footer", ftr), quick(ftr), h("p", { class: "muted small" }, "Headers and footers appear when you print or export to PDF.")],
    [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 460 }).result.then((v) => v === "ok" && setPrint({ header: hdr.value, footer: ftr.value }));
}

// ---------- Sort & text to columns ----------

export function showSort() {
  const r = ops.dataRange();
  if (!r) return toast("Select a cell in your data first.");
  const hdr = h("input", { type: "checkbox", checked: ops.hasHeaderRow(r) }) as HTMLInputElement;
  const colLabel = (c: number) => {
    const v = hdr.checked ? S.wb.value(sheet(), r.r1, c) : null;
    return v !== null && v !== "" && !isErr(v) ? `${String(v)} (${colName(c)})` : `Column ${colName(c)}`;
  };
  const levels = h("div", { class: "sort-levels" });
  const addLevel = (col = Math.max(r.c1, Math.min(r.c2, S.sel.active.col)), desc = false) => {
    if (levels.childElementCount >= 6) return;
    const c = h("select", { class: "input" }, ...Array.from({ length: r.c2 - r.c1 + 1 }, (_, i) => h("option", { value: String(r.c1 + i), selected: r.c1 + i === col }, colLabel(r.c1 + i)))) as HTMLSelectElement;
    const o = h("select", { class: "input" }, h("option", { value: "asc", selected: !desc }, "A to Z / smallest first"), h("option", { value: "desc", selected: desc }, "Z to A / largest first")) as HTMLSelectElement;
    const row = h("div", { class: "row gap sort-level" }, h("span", { class: "muted small", style: "width:56px" }, levels.childElementCount ? "Then by" : "Sort by"), c, o,
      h("button", { class: "icon-btn", title: "Remove", onclick: () => { if (levels.childElementCount > 1) row.remove(); } }, icon("X", 14)));
    levels.append(row);
  };
  addLevel();
  hdr.addEventListener("change", () => levels.querySelectorAll("select:first-of-type").forEach((s) => (s as HTMLSelectElement).querySelectorAll("option").forEach((o) => (o.textContent = colLabel(+o.value)))));
  openDialog("Sort", [
    h("div", { class: "row gap" }, h("button", { class: "btn", onclick: () => addLevel(r.c1) }, icon("Plus", 14), " Add level"), h("span", { class: "flex" }), h("label", { class: "check" }, hdr, " My data has headers")),
    levels,
    h("p", { class: "muted small" }, `Sorting ${rangeAddr(r)}.`),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 520 }).result.then((v) => {
    if (v !== "ok") return;
    const keys = [...levels.querySelectorAll(".sort-level")].map((row) => {
      const [c, o] = row.querySelectorAll("select") as unknown as HTMLSelectElement[];
      return { col: +c.value, desc: o.value === "desc" };
    });
    ops.sortBy(false, keys, hdr.checked);
  });
}

export function showTextToColumns() {
  const delim = h("select", { class: "input" }, ...[[",", "Comma"], ["\t", "Tab"], [";", "Semicolon"], [" ", "Space"], ["|", "Pipe |"], ["-", "Dash -"], ["/", "Slash /"]].map(([v, l]) => h("option", { value: v }, l))) as HTMLSelectElement;
  const other = h("input", { class: "input", placeholder: "Other", maxlength: "3", style: "width:70px" }) as HTMLInputElement;
  const r = normRange(curRange());
  const first = S.wb.value(sheet(), r.r1, r.c1);
  const preview = h("div", { class: "muted small" });
  const upd = () => {
    const d = other.value || delim.value;
    preview.textContent = typeof first === "string" ? `Preview: ${(d === " " ? first.trim().split(/\s+/) : first.split(d)).map((s) => `[${s.trim()}]`).join(" ")}` : "Select a column of text first.";
  };
  delim.addEventListener("change", upd);
  other.addEventListener("input", upd);
  if (typeof first === "string" && first.includes("\t")) delim.value = "\t";
  else if (typeof first === "string" && first.includes(";") && !first.includes(",")) delim.value = ";";
  upd();
  openDialog("Text to Columns", [h("div", { class: "row gap" }, field("Split at", delim), field("Other", other)), preview, h("p", { class: "muted small" }, "The columns to the right are overwritten.")],
    [{ label: "Cancel", value: "cancel" }, { label: "Split", value: "ok", primary: true }], { width: 420 }).result.then((v) => v === "ok" && ops.textToColumns(other.value || delim.value));
}

// ---------- Conditional formatting ----------

function cfRange(): string {
  return ops.selectedRanges().map(rangeAddr).join(" ");
}

function addRule(rule: Omit<CondRule, "id" | "range">) {
  const range = cfRange();
  ops.tx("Conditional Formatting", () => sheet().cond.push({ ...(rule as CondRule), id: uid("cf"), range }));
}

function ruleDialog(title: string, label: string, kind: "gt" | "lt" | "between" | "eq" | "contains" | "top" | "bottom" | "date") {
  const a = h("input", { class: "input", placeholder: kind === "contains" ? "text" : "value or =formula" }) as HTMLInputElement;
  const b = h("input", { class: "input", placeholder: "and" }) as HTMLInputElement;
  const pct = h("input", { type: "checkbox" }) as HTMLInputElement;
  if (kind === "top" || kind === "bottom") a.value = "10";
  const style = h("select", { class: "input" }, ...CF_PRESETS.map((p, i) => h("option", { value: String(i) }, p.label))) as HTMLSelectElement;
  const body = [
    h("p", {}, label),
    h("div", { class: "row gap" }, a, kind === "between" ? h("span", {}, "and") : null, kind === "between" ? b : null, kind === "top" || kind === "bottom" ? h("label", { class: "check" }, pct, " %") : null),
    field("with", style),
  ].filter(Boolean) as HTMLElement[];
  openDialog(title, body, [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 420 }).result.then((v) => {
    if (v !== "ok" || !a.value.trim()) return;
    const st = CF_PRESETS[+style.value].style;
    if (kind === "contains") addRule({ type: "text", op: "contains", a: a.value, style: st } as never);
    else if (kind === "top" || kind === "bottom") addRule({ type: kind, n: Math.max(1, parseInt(a.value) || 10), percent: pct.checked, style: st } as never);
    else addRule({ type: "cell", op: kind === "date" ? "eq" : kind, a: a.value.trim(), b: kind === "between" ? b.value.trim() : undefined, style: st } as never);
  });
}

/** Formats whole rows (or any cells) where a formula is true. */
function formulaRuleDialog() {
  const r = ops.selectedRanges()[0];
  const first = addr(r.r1, r.c1);
  const input = h("input", { class: "input", placeholder: `=$${colName(r.c1)}${r.r1 + 1}>100`, spellcheck: false }) as HTMLInputElement;
  const style = h("select", { class: "input" }, ...CF_PRESETS.map((p, i) => h("option", { value: String(i) }, p.label))) as HTMLSelectElement;
  openDialog("New Rule With a Formula", [
    h("p", {}, `Format the cells in ${rangeAddr(r)} where this formula is true. Write it for ${first}, the first cell; it moves along for the others.`),
    field("Formula", input), field("with", style),
    h("p", { class: "muted small" }, `To colour a whole row by the value in one column, keep that column fixed with $, for example =$${colName(r.c2)}${r.r1 + 1}="Late".`),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], {
    width: 460,
    onButton: (v) => {
      if (v !== "ok") return;
      const f = input.value.trim().replace(/^=/, "");
      try {
        parseFormula(f);
      } catch (e) {
        toast(e instanceof Error ? e.message : "That formula can't be read.");
        return false;
      }
      addRule({ type: "formula", formula: f, style: CF_PRESETS[+style.value].style } as never);
    },
  });
}

export function condFormatMenu(anchor?: HTMLElement) {
  const at = anchor ?? document.querySelector<HTMLElement>('[data-cmd="data.condFormat"]') ?? document.body;
  const sub = (items: Parameters<typeof popupMenu>[1]) => () => setTimeout(() => popupMenu(at, items), 0);
  popupMenu(at, [
    { label: "Highlight cells rules ▸", icon: "Highlighter", run: sub([
      { label: "Greater than…", run: () => ruleDialog("Greater Than", "Format cells that are greater than:", "gt") },
      { label: "Less than…", run: () => ruleDialog("Less Than", "Format cells that are less than:", "lt") },
      { label: "Between…", run: () => ruleDialog("Between", "Format cells that are between:", "between") },
      { label: "Equal to…", run: () => ruleDialog("Equal To", "Format cells that are equal to:", "eq") },
      { label: "Text that contains…", run: () => ruleDialog("Text That Contains", "Format cells that contain the text:", "contains") },
      { label: "Duplicate values", run: () => addRule({ type: "duplicate", style: CF_PRESETS[0].style } as never) },
      { label: "Unique values", run: () => addRule({ type: "unique", style: CF_PRESETS[2].style } as never) },
      { label: "Blank cells", run: () => addRule({ type: "blank", style: CF_PRESETS[1].style } as never) },
      { label: "Errors", run: () => addRule({ type: "error", style: CF_PRESETS[0].style } as never) },
    ]) },
    { label: "Top/bottom rules ▸", icon: "ArrowUpWideNarrow", run: sub([
      { label: "Top 10 items…", run: () => ruleDialog("Top 10 Items", "Format cells that rank in the top:", "top") },
      { label: "Bottom 10 items…", run: () => ruleDialog("Bottom 10 Items", "Format cells that rank in the bottom:", "bottom") },
      { label: "Above average", run: () => addRule({ type: "aboveAvg", style: CF_PRESETS[2].style } as never) },
      { label: "Below average", run: () => addRule({ type: "belowAvg", style: CF_PRESETS[0].style } as never) },
    ]) },
    { label: "Data bars ▸", icon: "ChartBarBig", run: sub(([["Blue", "#638ec6"], ["Green", "#63be7b"], ["Red", "#f8696b"], ["Orange", "#ffb628"], ["Purple", "#bd5cd0"]] as const).map(([l, c]) => ({ label: l, run: () => addRule({ type: "dataBar", color: c } as never) }))) },
    { label: "Colour scales ▸", icon: "PaintBucket", run: sub([
      { label: "Green – yellow – red", run: () => addRule({ type: "colorScale", colors: ["#63be7b", "#ffeb84", "#f8696b"] } as never) },
      { label: "Red – yellow – green", run: () => addRule({ type: "colorScale", colors: ["#f8696b", "#ffeb84", "#63be7b"] } as never) },
      { label: "White – green", run: () => addRule({ type: "colorScale", colors: ["#ffffff", "#63be7b"] } as never) },
      { label: "White – red", run: () => addRule({ type: "colorScale", colors: ["#ffffff", "#f8696b"] } as never) },
      { label: "Blue – white – red", run: () => addRule({ type: "colorScale", colors: ["#5a8ac6", "#ffffff", "#f8696b"] } as never) },
    ]) },
    { label: "Icon sets ▸", icon: "TrafficCone", run: sub([
      ...ICON_SETS.map((x) => {
        const b = h("button", { class: "popup-item", role: "menuitem", onclick: () => { closePopups(); addRule({ type: "icons", set: x.set } as never); } }, h("span", { class: "icon-row" }), h("span", { class: "popup-label" }, x.label));
        b.firstElementChild!.innerHTML = Array.from({ length: x.count }, (_, i) => iconSvg({ set: x.set, index: x.count - 1 - i }, 14)).join("");
        return b;
      }),
      "sep",
      { label: "3 traffic lights, lowest is best", run: () => addRule({ type: "icons", set: "3TrafficLights1", reverse: true } as never) },
    ]) },
    "sep",
    { label: "New rule with a formula…", icon: "SquareFunction", run: () => formulaRuleDialog() },
    { label: "Clear rules from selected cells", icon: "Eraser", run: () => clearCondFormats(true) },
    { label: "Clear rules from entire sheet", icon: "Eraser", run: () => clearCondFormats(false) },
    { label: "Manage rules…", icon: "ListChecks", run: () => manageRules() },
  ]);
}

export function clearCondFormats(selectionOnly = false) {
  const sel = ops.selectedRanges();
  ops.tx("Clear Rules", () => {
    const sh = sheet();
    if (!selectionOnly) sh.cond = [];
    else sh.cond = sh.cond.filter((r) => !r.range.split(/[ ,]+/).some((t) => { const rr = parseRange(t); return rr && sel.some((s) => s.r1 <= rr.r2 && s.r2 >= rr.r1 && s.c1 <= rr.c2 && s.c2 >= rr.c1); }));
  });
}

function describeRule(r: CondRule): string {
  switch (r.type) {
    case "cell": return `Cell value ${({ gt: ">", lt: "<", ge: "≥", le: "≤", eq: "=", ne: "≠", between: "between" })[r.op]} ${r.a}${r.b ? ` and ${r.b}` : ""}`;
    case "text": return `Text ${r.op} "${r.a}"`;
    case "top": case "bottom": return `${r.type === "top" ? "Top" : "Bottom"} ${r.n}${r.percent ? "%" : ""}`;
    case "dataBar": return "Data bar";
    case "colorScale": return `${r.colors.length}-colour scale`;
    case "formula": return `Formula: =${r.formula}`;
    case "icons": return `Icons: ${ICON_SETS.find((x) => x.set === r.set)?.label ?? r.set}${r.reverse ? " (reversed)" : ""}`;
    default: return ({ aboveAvg: "Above average", belowAvg: "Below average", duplicate: "Duplicate values", unique: "Unique values", blank: "Blank cells", error: "Errors" } as Record<string, string>)[r.type];
  }
}

function manageRules() {
  const list = h("div", { class: "name-list" });
  const render = () => {
    list.innerHTML = "";
    const rules = sheet().cond;
    if (!rules.length) list.append(h("p", { class: "muted" }, "This sheet has no conditional formatting rules."));
    rules.forEach((r, i) => {
      const s = "style" in r ? r.style : undefined;
      const sw = r.type === "icons" ? h("span", { class: "rule-swatch" }) : h("span", { class: "rule-swatch", style: r.type === "dataBar" ? `background:linear-gradient(90deg,${r.color} 60%,transparent 60%)` : r.type === "colorScale" ? `background:linear-gradient(90deg,${r.colors.join(",")})` : `background:${s?.fill ?? "transparent"};color:${s?.color ?? "inherit"};font-weight:${s?.bold ? 700 : 400}` }, "Abc");
      if (r.type === "icons") sw.innerHTML = [2, 1, 0].map((i) => iconSvg({ set: r.set, index: i }, 12)).join("");
      list.append(h("div", { class: "name-row" }, sw, h("span", {}, describeRule(r)), h("span", { class: "muted small" }, r.range),
        h("button", { class: "icon-btn", title: "Move up", disabled: i === 0, onclick: () => { ops.tx("Reorder Rules", () => { const c = sheet().cond; [c[i - 1], c[i]] = [c[i], c[i - 1]]; }); render(); } }, icon("ArrowUp", 14)),
        h("button", { class: "icon-btn", title: "Delete", onclick: () => { ops.tx("Delete Rule", () => sheet().cond.splice(i, 1)); render(); } }, icon("Trash2", 14))));
    });
  };
  render();
  openDialog("Conditional Formatting Rules", [list], undefined, { width: 560 });
}

// ---------- Statistics ----------

export function showStatistics() {
  let cells = 0, formulas = 0, notes = 0, charts = 0, errors = 0;
  for (const sh of S.wb.sheets) {
    charts += sh.charts.length;
    for (const [k, c] of sh.cells) {
      if (c.v !== undefined || c.f) cells++;
      if (c.f) {
        formulas++;
        const v = S.wb.value(sh, Math.floor(k / MAX_COLS), k % MAX_COLS);
        if (isErr(v)) errors++;
      }
      if (c.note) notes++;
    }
  }
  const sh = sheet();
  const cr = S.wb.contentRange(sh);
  const row = (k: string, v: string | number) => h("tr", {}, h("td", {}, k), h("td", { class: "num-cell" }, typeof v === "number" ? v.toLocaleString("en-GB") : v));
  openDialog("Workbook Statistics", [
    h("div", { class: "pane-sub" }, "Current sheet"),
    h("table", { class: "stats" }, row("End of sheet", cr ? addr(cr.r2, cr.c2) : "A1"), row("Cells with data", [...sh.cells.values()].filter((c) => c.v !== undefined || c.f).length), row("Merged areas", sh.merges.length)),
    h("div", { class: "pane-sub" }, "Workbook"),
    h("table", { class: "stats" }, row("Sheets", S.wb.sheets.length), row("Cells with data", cells), row("Formulas", formulas), row("Formulas showing errors", errors), row("Charts", charts), row("Notes", notes), row("Names", S.wb.names.size)),
  ], undefined, { width: 380 });
}

// ---------- Options ----------

export async function showOptions(section: "general" | "ai" = "general") {
  const s = S.settings;
  const author = h("input", { class: "input", value: s.authorName, placeholder: "Saved as the workbook's author" }) as HTMLInputElement;
  const autosave = h("input", { type: "checkbox", checked: s.autosave }) as HTMLInputElement;
  const dark = h("input", { type: "checkbox", checked: s.darkMode }) as HTMLInputElement;
  const font = h("input", { class: "input", value: s.defaultFont, list: "opt-fonts" }) as HTMLInputElement;
  const fonts = h("datalist", { id: "opt-fonts" }, ...["Aptos Narrow", "Aptos", "Calibri", "Arial", "Segoe UI", "Verdana", "Tahoma", "Cambria"].map((f) => h("option", { value: f })));
  const size = h("input", { class: "input", type: "number", min: "6", max: "36", step: "0.5", value: String(s.defaultFontSize) }) as HTMLInputElement;
  const currency = h("select", { class: "input" }, ...["£", "€", "$", "¥", "₹", "CHF", "kr"].map((c) => h("option", { value: c, selected: c === s.currencySymbol }, c))) as HTMLSelectElement;

  const aiUi = aiSettingsSection();
  const general = h("div", { class: "opt-section" },
    h("div", { class: "pane-sub" }, "General"),
    field("Your name", author),
    h("div", { class: "grid2" }, field("Font for new workbooks", font), field("Font size", size)),
    field("Currency symbol", currency), fonts,
    h("label", { class: "check" }, autosave, " AutoSave every 30 seconds (workbooks already saved as .xlsx)"),
    h("label", { class: "check" }, dark, " Dark mode"));

  const d = openDialog("Options", section === "ai" ? [aiUi.el, general] : [general, aiUi.el], [{ label: "Cancel", value: "cancel" }, { label: "Save", value: "ok", primary: true }], { width: 540 });
  if ((await d.result) !== "ok") return;
  await aiUi.save();
  S.settings = await window.api.setSettings({
    authorName: author.value.trim(),
    autosave: autosave.checked,
    darkMode: dark.checked,
    defaultFont: font.value.trim() || "Aptos Narrow",
    defaultFontSize: Math.max(6, Math.min(36, +size.value || 11)),
    currencySymbol: currency.value,
  });
  updateProviderBadge();
  S.refresh();
  toast("Options saved");
}

function aiSettingsSection(): { el: HTMLElement; save: () => Promise<void> } {
  const s = S.settings.ai;
  const models: Record<string, string> = { ...s.models };
  const urls: Record<string, string> = { ...s.urls };
  const pendingKeys: Record<string, string | null> = {};
  const loaded: Record<string, ModelInfo[]> = {};
  let freeOnly = s.freeOnly;
  let current = providerById(s.provider).id;

  const opt = (p: (typeof PROVIDERS)[number]) => h("option", { value: p.id, selected: p.id === current }, p.label + (s.keys[p.id] ? "  ✓" : ""));
  const provider = h("select", { class: "input" },
    h("optgroup", { label: "Free options" }, ...PROVIDERS.filter((p) => p.free).map(opt)),
    h("optgroup", { label: "Paid" }, ...PROVIDERS.filter((p) => !p.free).map(opt))) as HTMLSelectElement;
  const box = h("div", { class: "ai-prov-box" });

  const saveKeyNow = async (id: string) => {
    if (id in pendingKeys) {
      S.settings = await window.api.setApiKey(id, pendingKeys[id]);
      delete pendingKeys[id];
    }
  };
  const cleanErr = (err: unknown) => (err instanceof Error ? err.message : String(err)).replace(/^Error invoking remote method '[^']+': (\w*Error: )?/, "");

  const render = () => {
    const p = providerById(current);
    box.innerHTML = "";
    const hasKey = S.settings.ai.keys[p.id];
    box.append(h("p", { class: "muted small ai-cost" }, p.free ? h("span", { class: "badge-free" }, "FREE") : null, " ", p.cost));
    if (p.editableUrl) {
      const url = h("input", { class: "input", value: urls[p.id] ?? p.baseUrl, placeholder: "https://…/v1" }) as HTMLInputElement;
      url.addEventListener("input", () => (urls[p.id] = url.value.trim()));
      box.append(field("Address", url));
    }
    if (p.needsKey || p.id === "custom") {
      const key = h("input", { class: "input", type: "password", autocomplete: "off", placeholder: hasKey ? "•••••••• saved (type to replace)" : p.keyPlaceholder ?? "API key" }) as HTMLInputElement;
      key.addEventListener("input", () => (pendingKeys[p.id] = key.value.trim() || null));
      const remove = h("button", { class: "btn", onclick: async () => { pendingKeys[p.id] = null; await saveKeyNow(p.id); toast("Key removed"); render(); } }, "Remove");
      box.append(h("label", { class: "field" }, h("span", {}, "API key"), h("div", { class: "row gap" }, key, hasKey ? remove : null)));
      if (p.keyUrl) box.append(h("p", { class: "muted small" }, h("a", { href: "#", onclick: (e: Event) => { e.preventDefault(); window.api.openExternal(p.keyUrl!); } }, `Get a ${p.free ? "free " : ""}key ↗`), " Keys are stored encrypted on this PC and only sent to that service."));
    }
    const list = loaded[p.id] ?? p.suggested;
    const sel = h("select", { class: "input" }) as HTMLSelectElement;
    const fillSelect = () => {
      sel.innerHTML = "";
      const shown = freeOnly && p.id === "openrouter" ? list.filter((m) => m.free) : list;
      if (!shown.length) sel.append(h("option", { value: "" }, p.id === "ollama" ? "(no models downloaded yet)" : "(press Load models)"));
      for (const m of shown) sel.append(h("option", { value: m.id, selected: m.id === models[p.id] }, (m.free && p.id === "openrouter" ? "🆓 " : "") + (m.label && m.label !== m.id ? `${m.label}  ·  ${m.id}` : m.id)));
      if (models[p.id] && !shown.some((m) => m.id === models[p.id])) sel.prepend(h("option", { value: models[p.id], selected: true }, models[p.id]));
    };
    fillSelect();
    const custom = h("input", { class: "input", placeholder: "Or type any model name", value: "" }) as HTMLInputElement;
    sel.addEventListener("change", () => { models[p.id] = sel.value; custom.value = ""; });
    custom.addEventListener("input", () => { models[p.id] = custom.value.trim() || sel.value; });
    const status = h("span", { class: "muted small" });
    const load = h("button", { class: "btn", onclick: async () => {
      status.textContent = "Loading…";
      try {
        await saveKeyNow(p.id);
        loaded[p.id] = await window.api.listModels(p.id, { url: urls[p.id], freeOnly });
        status.textContent = `${loaded[p.id].length} models`;
        render();
      } catch (err) {
        status.textContent = "";
        alertBox("Couldn't load models", cleanErr(err));
      }
    } }, icon("RefreshCw", 14), " Load models");
    box.append(field("Model", sel), h("div", { class: "row gap", style: "margin:-4px 0 8px" }, custom, load), status);
    if (p.id === "openrouter") {
      const fo = h("input", { type: "checkbox", checked: freeOnly }) as HTMLInputElement;
      fo.addEventListener("change", () => { freeOnly = fo.checked; fillSelect(); });
      box.append(h("label", { class: "check" }, fo, " Free models only"));
    }
    if (p.id === "ollama") {
      const dl = h("select", { class: "input" }, ...p.suggested.map((m) => h("option", { value: m.id }, m.label ?? m.id))) as HTMLSelectElement;
      const bar = h("div", { class: "dl-bar" }, h("span"));
      const dlStatus = h("div", { class: "muted small" });
      const go = h("button", { class: "btn", onclick: async () => {
        const model = dl.value;
        go.setAttribute("disabled", "");
        bar.classList.add("on");
        const off = window.api.onOllamaPull((pr) => {
          if (pr.model !== model) return;
          dlStatus.textContent = pr.progress != null && pr.progress < 1 ? `${pr.status} ${Math.round(pr.progress * 100)}%` : pr.status;
          (bar.firstElementChild as HTMLElement).style.width = `${Math.round((pr.progress ?? 0) * 100)}%`;
        });
        try {
          await window.api.pullOllamaModel(model, urls.ollama);
          models.ollama = model;
          toast(`${model} is ready to use`);
          loaded.ollama = await window.api.listModels("ollama", { url: urls.ollama });
          render();
        } catch (err) {
          dlStatus.textContent = "";
          alertBox("Download failed", cleanErr(err));
        } finally {
          off();
          go.removeAttribute("disabled");
        }
      } }, icon("Download", 14), " Download");
      box.append(h("div", { class: "pane-sub", style: "margin-top:12px" }, "Download a free model"), h("div", { class: "row gap" }, dl, go), bar, dlStatus);
    }
    if (p.note) box.append(h("p", { class: "muted small" }, p.note));
  };
  provider.addEventListener("change", () => { current = provider.value; render(); });
  render();

  const el = h("div", { class: "opt-section" }, h("div", { class: "pane-sub" }, "AI Assistant"), field("Provider", provider), box);
  const save = async () => {
    for (const id of Object.keys(pendingKeys)) {
      try {
        await saveKeyNow(id);
      } catch (err) {
        alertBox("Couldn't save the key", cleanErr(err));
      }
    }
    S.settings = await window.api.setSettings({ ai: { provider: current, models, urls, freeOnly } });
  };
  return { el, save };
}

// ---------- Templates gallery ----------

export function templateGallery(onPick: (t: Template) => void): HTMLElement {
  const wrap = h("div", { class: "tpl-grid" });
  for (const t of TEMPLATES) {
    const thumb = h("div", { class: "tpl-thumb xl", style: `--tc:${t.color}` },
      h("div", { class: "tpl-sheet" }, ...Array.from({ length: 8 }, (_, i) => h("div", { class: "tpl-row" + (i === 1 ? " head" : "") }, ...Array.from({ length: 4 }, () => h("span"))))),
      h("div", { class: "tpl-icon" }, icon(t.icon, 30)));
    wrap.append(h("button", { class: "tpl-card", onclick: () => onPick(t) }, thumb, h("div", { class: "tpl-name" }, t.name), h("div", { class: "muted small" }, t.description)));
  }
  return wrap;
}

// ---------- About & shortcuts ----------

export function showAbout() {
  openDialog("About", [
    h("img", { class: "about-logo", src: logoLockup, alt: "A.S.D Excel" }),
    h("p", { class: "muted", style: "text-align:center" }, `Version ${__APP_VERSION__}  ·  `,
      h("a", { href: "#", onclick: (e: Event) => { e.preventDefault(); import("./features/updates").then((m) => m.checkForUpdatesNow()); } }, "Check for updates")),
    h("p", {}, "A spreadsheet for Windows and Android that opens and saves Excel (.xlsx, .xls, .xlsb, .xltx), OpenDocument (.ods) and CSV files, opens Numbers files too, with formulas, charts, filters, conditional formatting, templates, printing and an AI assistant."),
    h("p", { class: "muted small" }, "Copyright © 2026 Alastair Duncan. Built with Electron and ExcelJS. Excel is a trademark of Microsoft; this app is not affiliated with Microsoft."),
  ], undefined, { width: 460 });
}

export function showShortcuts() {
  const rows: [string, string][] = [
    ["Ctrl+N / Ctrl+O / Ctrl+S", "New / Open / Save"], ["F12", "Save As"], ["Ctrl+P", "Print"],
    ["F2", "Edit the active cell"], ["Enter / Tab", "Confirm and move down / right"], ["Alt+Enter", "New line in a cell"], ["Esc", "Cancel editing"],
    ["Ctrl+Arrow", "Jump to the edge of data"], ["Shift+Arrow", "Extend the selection"], ["Ctrl+Home / Ctrl+End", "First / last cell"],
    ["Ctrl+Space / Shift+Space", "Select column / row"], ["Ctrl+A", "Select region, then all"],
    ["Ctrl+C / X / V", "Copy / Cut / Paste"], ["Ctrl+Shift+V", "Paste values"], ["Ctrl+D / Ctrl+R", "Fill down / right"],
    ["Ctrl+Z / Ctrl+Y", "Undo / Redo"], ["Delete", "Clear contents"],
    ["Ctrl+B / I / U", "Bold / Italic / Underline"], ["Ctrl+1", "Format Cells"], ["Ctrl+Shift+$ / % / #", "Currency / percent / date"],
    ["Alt+=", "AutoSum"], ["F4 (while editing)", "Cycle $ in a reference"], ["Shift+F3", "Insert Function"], ["F9", "Calculate now"], ["Ctrl+`", "Show formulas"],
    ["Ctrl+;  /  Ctrl+Shift+:", "Insert date / time"], ["Ctrl+K", "Insert link"], ["Shift+F2", "Note"],
    ["Ctrl+F / Ctrl+H", "Find / Replace"], ["Ctrl+G or F5", "Go To"], ["Ctrl+Shift+L", "Filter"],
    ["Ctrl+PgUp / PgDn", "Previous / next sheet"], ["Shift+F11", "New sheet"], ["Ctrl+- / Ctrl++", "Delete / insert cells"],
    ["Ctrl+Shift+A", "AI Assistant"], ["Ctrl+Shift+P", "Command palette"], ["Ctrl+Wheel", "Zoom"],
  ];
  openDialog("Keyboard Shortcuts", h("table", { class: "stats" }, ...rows.map(([k, v]) => h("tr", {}, h("td", {}, h("kbd", {}, k)), h("td", {}, v)))), undefined, { width: 520 });
}

void confirmBox;
void MAX_ROWS;
