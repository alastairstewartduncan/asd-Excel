// In-cell editing and the formula bar: typing, formulas with point-and-click references,
// function autocomplete and help, and colour-coded references.
import { addr, colName, normRange, parseRange, quoteSheet, rangeAddr, type Range } from "../engine/address";
import { editText } from "../engine/format";
import { FUNCTION_NAMES, HELP } from "../engine/library";
import { formulaRefs, tokenize } from "../engine/parser";
import { S, curRange } from "../state";
import { h } from "../ui/dom";
import { cellRect, fontFor, focusGrid, gridHooks, hostEl, redraw, scrollToCell } from "./grid";
import { clampCol, clampRow, selectCell, selectRange } from "./select";

export interface EditState {
  row: number;
  col: number;
  sheetId: string;
  /** "enter": started by typing (arrows commit); "edit": F2 or double-click (arrows move the caret). */
  mode: "enter" | "edit";
  /** Last reference inserted by pointing, so the next point replaces it. */
  point?: { start: number; end: number; anchor: { row: number; col: number }; sheet?: string };
}

export let editing: EditState | null = null;

let cellInput: HTMLTextAreaElement;
let barInput: HTMLTextAreaElement;
let nameBox: HTMLInputElement;
let acList: HTMLElement;
let fnTip: HTMLElement;
let acItems: string[] = [];
let acIndex = 0;
/** Where typing goes while editing: the cell or the formula bar. */
let activeInput: HTMLTextAreaElement;

/** Commits the text into the cell; returns false to keep editing (e.g. a bad formula). */
export const editorHooks = {
  commit: (_row: number, _col: number, _text: string): boolean => true,
};

const REF_COLORS = ["#2f6fd6", "#d13438", "#7a3fbf", "#107c41", "#ca5010", "#008b8b", "#b4009e", "#8e562e"];

export function buildFormulaBar(): HTMLElement {
  nameBox = h("input", { class: "name-box", id: "name-box", title: "Name Box: type a cell or range and press Enter", spellcheck: false }) as HTMLInputElement;
  nameBox.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      goToText(nameBox.value);
      focusGrid();
    } else if (e.key === "Escape") {
      e.preventDefault();
      updateFormulaBar();
      focusGrid();
    }
  });
  nameBox.addEventListener("focus", () => nameBox.select());
  barInput = h("textarea", { class: "formula-input", id: "formula-input", rows: 1, spellcheck: false, "aria-label": "Formula bar" }) as HTMLTextAreaElement;
  barInput.addEventListener("focus", () => {
    if (!editing) startEdit(undefined, "edit", barInput);
    activeInput = barInput;
  });
  barInput.addEventListener("input", () => onInput(barInput));
  barInput.addEventListener("keydown", (e) => onKey(e, barInput));
  barInput.addEventListener("click", () => onCaret(barInput));
  const cancel = h("button", { class: "fx-btn", title: "Cancel (Esc)", onclick: () => cancelEdit() }, "✕");
  const enter = h("button", { class: "fx-btn", title: "Enter", onclick: () => commitEdit(0, 0) }, "✓");
  const fx = h("button", { class: "fx-btn fx", title: "Insert Function (Shift+F3)", onclick: () => import("../commands").then((m) => m.run("fn.insert")) }, h("i", {}, "fx"));
  return h("div", { class: "formula-bar", id: "formula-bar" },
    nameBox,
    h("div", { class: "fx-buttons" }, cancel, enter, fx),
    h("div", { class: "formula-wrap" }, barInput));
}

export function buildCellEditor(host: HTMLElement) {
  cellInput = h("textarea", { class: "cell-editor", id: "cell-editor", spellcheck: false, wrap: "off" }) as HTMLTextAreaElement;
  cellInput.addEventListener("input", () => onInput(cellInput));
  cellInput.addEventListener("keydown", (e) => onKey(e, cellInput));
  cellInput.addEventListener("click", () => onCaret(cellInput));
  acList = h("div", { class: "ac-list" });
  fnTip = h("div", { class: "fn-tip" });
  host.append(cellInput);
  document.body.append(acList, fnTip);
  activeInput = cellInput;
  gridHooks.point = pointHandler;
}

/** Updates the name box and formula bar for the active cell. */
export function updateFormulaBar() {
  if (!nameBox) return;
  const r = normRange(curRange());
  const a = S.sel.active;
  if (document.activeElement !== nameBox) {
    const single = r.r1 === r.r2 && r.c1 === r.c2 || !!S.wb.mergeAt(S.wb.sheet, a.row, a.col);
    nameBox.value = single ? addr(a.row, a.col) : pendingSize ?? addr(a.row, a.col);
  }
  if (!editing) {
    const cell = S.wb.getCell(S.wb.sheet, a.row, a.col);
    // A cell filled by a formula elsewhere shows that formula in grey: it can only be changed where it was typed.
    const from = cell?.f === undefined && cell?.v === undefined ? S.wb.spillAt(S.wb.sheet, a.row, a.col) : null;
    const source = from && S.wb.getCell(S.wb.sheet, from.row, from.col)?.f;
    barInput.value = source ? "=" + source : cell?.f !== undefined ? "=" + cell.f : editText(cell?.v, cell?.s?.numFmt);
    barInput.classList.toggle("spilled", !!source);
    barInput.title = from && source ? `This value comes from the formula in ${addr(from.row, from.col)}` : "";
    autoGrowBar();
  }
}
let pendingSize: string | undefined;

function autoGrowBar() {
  barInput.style.height = "auto";
  const lines = Math.min(5, barInput.value.split("\n").length);
  barInput.style.height = `${Math.max(24, lines * 18 + 6)}px`;
}

export function goToText(text: string) {
  const t = text.trim();
  if (!t) return;
  let sheetName: string | undefined;
  let ref = t;
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(t);
  if (m) {
    sheetName = (m[1] ?? m[2]).replace(/''/g, "'");
    ref = m[3];
  }
  const named = S.wb.names.get(t.toUpperCase());
  if (named) return goToText(named);
  if (sheetName) {
    const idx = S.wb.sheets.findIndex((s) => s.name.toLowerCase() === sheetName!.toLowerCase());
    if (idx < 0) return import("../ui/dom").then((d) => d.toast(`There's no sheet called ${sheetName}.`));
    S.wb.active = idx;
  }
  const r = parseRange(ref);
  if (!r) return import("../ui/dom").then((d) => d.toast(`"${t}" isn't a cell or range.`));
  selectRange(r);
  scrollToCell(r.r1, r.c1);
}

// ---------- start / commit / cancel ----------

export function isEditing() {
  return !!editing;
}

export function startEdit(initial?: string, mode: "enter" | "edit" = "edit", target: HTMLTextAreaElement = cellInput) {
  const { row, col } = S.sel.active;
  const cell = S.wb.getCell(S.wb.sheet, row, col);
  if (cell?.s && S.wb.sheet && isLockedForEdit()) return;
  barInput.classList.remove("spilled");
  editing = { row, col, sheetId: S.wb.sheet.id, mode };
  const text = initial ?? (cell?.f !== undefined ? "=" + cell.f : editText(cell?.v, cell?.s?.numFmt));
  scrollToCell(row, col);
  cellInput.value = text;
  barInput.value = text;
  activeInput = target;
  placeEditor();
  cellInput.classList.add("show");
  document.body.classList.add("editing");
  if (target === cellInput) {
    cellInput.focus();
    const end = text.length;
    cellInput.setSelectionRange(end, end);
  }
  onInput(target, true);
}

function isLockedForEdit() {
  return false;
}

function placeEditor() {
  if (!editing) return;
  const r = cellRect(editing.row, editing.col);
  const cell = S.wb.getCell(S.wb.sheet, editing.row, editing.col);
  const s = cell?.s;
  cellInput.style.font = fontFor(s);
  cellInput.style.color = s?.color ?? "";
  cellInput.style.background = s?.fill ?? "";
  cellInput.style.fontStyle = s?.italic ? "italic" : "";
  cellInput.style.textDecoration = s?.underline ? "underline" : s?.strike ? "line-through" : "";
  cellInput.style.textAlign = s?.align && !cellInput.value.startsWith("=") ? s.align : "left";
  cellInput.style.left = `${r.x}px`;
  cellInput.style.top = `${r.y}px`;
  cellInput.style.minWidth = `${r.w}px`;
  cellInput.style.minHeight = `${r.h}px`;
  cellInput.style.whiteSpace = s?.wrap ? "pre-wrap" : "pre";
  if (s?.wrap) cellInput.style.width = `${r.w}px`;
  else cellInput.style.width = "";
  growCellEditor();
}

function growCellEditor() {
  cellInput.style.height = "auto";
  cellInput.style.height = `${Math.max(cellInput.scrollHeight, parseFloat(cellInput.style.minHeight) || 0)}px`;
  if (!cellInput.style.width) {
    const host = hostEl();
    const max = host.clientWidth - parseFloat(cellInput.style.left) - 4;
    cellInput.style.width = "0px";
    cellInput.style.width = `${Math.min(max, Math.max(parseFloat(cellInput.style.minWidth) || 0, cellInput.scrollWidth + 8))}px`;
  }
}

export function commitEdit(dr: number, dc: number, opts: { array?: boolean; fillSelection?: boolean } = {}): boolean {
  if (!editing) return true;
  const e = editing;
  const text = activeInput.value;
  // Edits always land on the sheet where they started.
  const idx = S.wb.sheets.findIndex((s) => s.id === e.sheetId);
  if (idx >= 0 && idx !== S.wb.active) S.wb.active = idx;
  if (opts.fillSelection) {
    // Ctrl+Enter: the same entry in every selected cell.
    const ok = editorHooks.commit(-1, -1, text);
    if (!ok) return false;
  } else if (!editorHooks.commit(e.row, e.col, text)) return false;
  endEdit();
  if (dr || dc) {
    import("./select").then((m) => {
      if (!m.moveWithin(dr, dc)) {
        // Tab then Enter returns to the column where Tab started, like Excel.
        if (dr && tabStartCol !== null) {
          selectCell(e.row + dr, tabStartCol);
          tabStartCol = null;
        } else m.move(dr, dc);
      }
      scrollToCell(S.sel.active.row, S.sel.active.col);
    });
  } else S.refresh();
  return true;
}
let tabStartCol: number | null = null;

export function cancelEdit() {
  if (!editing) return;
  endEdit();
  S.refresh();
}

function endEdit() {
  editing = null;
  cellInput.classList.remove("show");
  cellInput.value = "";
  document.body.classList.remove("editing");
  hideAc();
  gridHooks.refHighlights = [];
  updateFormulaBar();
  redraw();
  focusGrid();
}

// ---------- typing ----------

function onInput(input: HTMLTextAreaElement, initial = false) {
  if (!editing) return;
  const other = input === cellInput ? barInput : cellInput;
  other.value = input.value;
  if (!initial && editing.point) editing.point = undefined;
  if (input === cellInput) growCellEditor();
  else {
    autoGrowBar();
    placeEditor();
  }
  autoGrowBar();
  highlightRefs(input.value);
  updateAutocomplete(input);
}

function onCaret(input: HTMLTextAreaElement) {
  if (!editing) return;
  editing.mode = "edit";
  editing.point = undefined;
  updateAutocomplete(input);
}

function highlightRefs(text: string) {
  if (!text.startsWith("=")) {
    gridHooks.refHighlights = [];
    redraw();
    return;
  }
  const refs = formulaRefs(text.slice(1));
  const colorOf = new Map<string, string>();
  gridHooks.refHighlights = refs.map((r) => {
    const k = r.ref.sheet + "!" + r.ref.r1 + ":" + r.ref.c1 + ":" + r.ref.r2 + ":" + r.ref.c2;
    if (!colorOf.has(k)) colorOf.set(k, REF_COLORS[colorOf.size % REF_COLORS.length]);
    return { range: { r1: r.ref.r1, c1: r.ref.c1, r2: r.ref.r2, c2: r.ref.c2 }, sheet: r.ref.sheet ?? sheetOfEdit(), color: colorOf.get(k)! };
  });
  redraw();
}

function sheetOfEdit() {
  return S.wb.sheets.find((s) => s.id === editing?.sheetId)?.name;
}

/** True when the caret sits where a reference can be inserted by pointing. */
function canPoint(): boolean {
  if (!editing) return false;
  const v = activeInput.value;
  if (!v.startsWith("=")) return false;
  const pos = activeInput.selectionStart ?? v.length;
  if (editing.point && editing.point.end === pos) return true;
  if (editing.mode === "edit" && activeInput === cellInput) {
    // In edit mode Excel still points when the caret follows an operator.
  }
  const before = v.slice(0, pos).trimEnd();
  return /[=(,+\-*/^&<>:;]$/.test(before);
}

function insertRef(r: Range, sheetName?: string) {
  if (!editing) return;
  const input = activeInput;
  const v = input.value;
  const start = editing.point ? editing.point.start : input.selectionStart ?? v.length;
  const end = editing.point ? editing.point.end : input.selectionEnd ?? v.length;
  const pre = sheetName && sheetName !== sheetOfEdit() ? `${quoteSheet(sheetName)}!` : "";
  const text = pre + rangeAddr(r);
  input.value = v.slice(0, start) + text + v.slice(end);
  const caret = start + text.length;
  input.setSelectionRange(caret, caret);
  const anchor = editing.point?.anchor ?? { row: r.r1, col: r.c1 };
  onInput(input);
  editing.point = { start, end: caret, anchor, sheet: sheetName };
  input.focus();
}

function pointHandler(r: Range, phase: "start" | "move" | "end"): boolean {
  if (!editing) return false;
  if (phase === "start") {
    if (!canPoint()) {
      // Clicking elsewhere commits the entry.
      if (!commitEdit(0, 0)) return true;
      return false;
    }
    editing.point = editing.point && editing.point.end === (activeInput.selectionStart ?? 0) ? editing.point : undefined;
  }
  insertRef(normRange(r), S.wb.sheet.name);
  if (phase === "end") activeInput.focus();
  return true;
}

// ---------- keys ----------

function onKey(e: KeyboardEvent, input: HTMLTextAreaElement) {
  if (!editing) {
    if (input === barInput && e.key === "Escape") focusGrid();
    return;
  }
  activeInput = input;
  // Autocomplete list
  if (acList.classList.contains("show")) {
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault();
      acIndex = (acIndex + (e.key === "ArrowDown" ? 1 : -1) + acItems.length) % acItems.length;
      renderAc();
      return;
    }
    if (e.key === "Tab" || (e.key === "Enter" && !e.ctrlKey && !e.altKey && !e.shiftKey && acTyped())) {
      e.preventDefault();
      acceptAc(input);
      return;
    }
    if (e.key === "Escape") {
      e.preventDefault();
      hideAc();
      return;
    }
  }
  const arrows: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
  if (e.key === "Enter") {
    if (e.altKey) {
      // New line inside the cell.
      e.preventDefault();
      const s = input.selectionStart ?? 0;
      input.setRangeText("\n", s, input.selectionEnd ?? s, "end");
      onInput(input);
      return;
    }
    e.preventDefault();
    if (e.ctrlKey && e.shiftKey) commitEdit(0, 0, { array: true });
    else if (e.ctrlKey) commitEdit(0, 0, { fillSelection: true });
    else commitEdit(e.shiftKey ? -1 : 1, 0);
    return;
  }
  if (e.key === "Tab") {
    e.preventDefault();
    if (tabStartCol === null) tabStartCol = editing.col;
    commitEdit(0, e.shiftKey ? -1 : 1);
    return;
  }
  if (e.key === "Escape") {
    e.preventDefault();
    cancelEdit();
    return;
  }
  if (e.key === "F2") {
    e.preventDefault();
    editing.mode = editing.mode === "edit" ? "enter" : "edit";
    return;
  }
  if (e.key === "F4" && input.value.startsWith("=")) {
    e.preventDefault();
    cycleAbsolute(input);
    return;
  }
  if (arrows[e.key] && input === cellInput) {
    const [dr, dc] = arrows[e.key];
    if (canPoint() && editing.mode === "enter" || (editing.point && editing.point.end === input.selectionStart)) {
      // Point mode: arrows pick a reference.
      e.preventDefault();
      const p = editing.point;
      const base = p ? lastPointCell(p) : { row: editing.row, col: editing.col };
      if (e.shiftKey && p) {
        const far = { row: clampRow(pointFar.row + dr), col: clampCol(pointFar.col + dc) };
        pointFar = far;
        insertRef(normRange({ r1: p.anchor.row, c1: p.anchor.col, r2: far.row, c2: far.col }), S.wb.sheet.name);
      } else {
        const next = { row: clampRow(base.row + dr), col: clampCol(base.col + dc) };
        pointFar = next;
        if (editing.point) editing.point.anchor = next;
        else editing.point = undefined;
        insertRef({ r1: next.row, c1: next.col, r2: next.row, c2: next.col }, S.wb.sheet.name);
        if (editing.point) editing.point.anchor = next;
      }
      scrollToCell(pointFar.row, pointFar.col);
      return;
    }
    if (editing.mode === "enter") {
      e.preventDefault();
      commitEdit(dr, dc);
      return;
    }
  }
  if ((e.key === "z" || e.key === "y") && e.ctrlKey) {
    // Let the text box undo its own typing.
    e.stopPropagation();
  }
}

let pointFar = { row: 0, col: 0 };
function lastPointCell(p: NonNullable<EditState["point"]>) {
  return pointFar.row !== undefined && p ? pointFar : p.anchor;
}

/** F4 cycles a reference through A1 → $A$1 → A$1 → $A1. */
function cycleAbsolute(input: HTMLTextAreaElement) {
  const text = input.value.slice(1);
  const caret = (input.selectionStart ?? input.value.length) - 1;
  let toks;
  try {
    toks = tokenize(text);
  } catch {
    return;
  }
  const t = toks.find((x) => x.type === "ref" && caret >= x.start && caret <= x.end) ?? [...toks].reverse().find((x) => x.type === "ref" && x.end <= caret);
  if (!t || !t.ref) return;
  const r = t.ref;
  const state = r.ar1 && r.ac1 ? 1 : r.ar1 ? 2 : r.ac1 ? 3 : 0;
  const next = (state + 1) % 4;
  const [ar, ac] = [[false, false], [true, true], [true, false], [false, true]][next];
  r.ar1 = r.ar2 = ar;
  r.ac1 = r.ac2 = ac;
  import("../engine/parser").then(({ refText }) => {
    const nt = refText(r);
    input.value = "=" + text.slice(0, t.start) + nt + text.slice(t.end);
    const pos = 1 + t.start + nt.length;
    input.setSelectionRange(pos, pos);
    onInput(input);
  });
}

// ---------- autocomplete ----------

function acTyped() {
  return acItems.length > 0;
}

function updateAutocomplete(input: HTMLTextAreaElement) {
  const v = input.value;
  const pos = input.selectionStart ?? v.length;
  if (!v.startsWith("=")) {
    hideAc();
    fnTip.classList.remove("show");
    return;
  }
  const before = v.slice(0, pos);
  const m = /(^=|[=(,+\-*/^&<>:;\s])([A-Za-z][A-Za-z0-9.]*)$/.exec(before);
  if (m && !/^[A-Za-z]{1,3}\d+$/.test(m[2])) {
    const q = m[2].toUpperCase();
    acItems = FUNCTION_NAMES.filter((n) => n.startsWith(q)).slice(0, 12);
    acIndex = 0;
    if (acItems.length && !(acItems.length === 1 && acItems[0] === q && v[pos] === "(")) {
      renderAc();
      positionPopup(acList, input);
      acList.classList.add("show");
    } else hideAc();
  } else hideAc();
  // Function help: the innermost open function before the caret.
  let depth = 0;
  let fn = "";
  let argIndex = 0;
  for (let i = before.length - 1; i >= 0; i--) {
    const ch = before[i];
    if (ch === '"') {
      const j = before.lastIndexOf('"', i - 1);
      if (j < 0) break;
      i = j;
      continue;
    }
    if (ch === ")") depth++;
    else if (ch === "(") {
      if (depth === 0) {
        const nm = /([A-Za-z][A-Za-z0-9.]*)$/.exec(before.slice(0, i));
        fn = nm ? nm[1].toUpperCase() : "";
        break;
      }
      depth--;
    } else if (ch === "," && depth === 0) argIndex++;
  }
  if (fn && HELP[fn] && !acList.classList.contains("show")) {
    const [syntax, help] = HELP[fn];
    const args = syntax.slice(syntax.indexOf("(") + 1, -1).split(/,\s*/);
    fnTip.innerHTML = "";
    fnTip.append(h("div", { class: "fn-syntax" }, `${fn}(`, ...args.flatMap((a, i) => [i ? ", " : "", i === Math.min(argIndex, args.length - 1) ? h("b", {}, a) : a]), ")"), h("div", { class: "fn-help" }, help));
    positionPopup(fnTip, input);
    fnTip.classList.add("show");
  } else fnTip.classList.remove("show");
}

function renderAc() {
  acList.innerHTML = "";
  acItems.forEach((n, i) => {
    const item = h("div", { class: "ac-item" + (i === acIndex ? " active" : "") }, h("span", { class: "ac-fx" }, "fx"), h("b", {}, n), h("span", { class: "ac-help" }, HELP[n]?.[1] ?? ""));
    item.addEventListener("mousedown", (e) => {
      e.preventDefault();
      acIndex = i;
      acceptAc(activeInput);
    });
    acList.append(item);
  });
}

function acceptAc(input: HTMLTextAreaElement) {
  const name = acItems[acIndex];
  if (!name) return;
  const v = input.value;
  const pos = input.selectionStart ?? v.length;
  const before = v.slice(0, pos).replace(/[A-Za-z][A-Za-z0-9.]*$/, "");
  const rest = v.slice(pos);
  input.value = before + name + "(" + rest;
  const caret = before.length + name.length + 1;
  input.setSelectionRange(caret, caret);
  hideAc();
  onInput(input);
  if (editing) editing.mode = "enter";
}

function hideAc() {
  acList?.classList.remove("show");
  fnTip?.classList.remove("show");
  acItems = [];
}

function positionPopup(el: HTMLElement, input: HTMLTextAreaElement) {
  const r = input.getBoundingClientRect();
  el.style.left = `${r.left}px`;
  el.style.top = `${r.bottom + 2}px`;
}

/** Shows the size of the selection in the name box while dragging (e.g. "3R x 2C"). */
export function showSelectionSize(r: Range | null) {
  pendingSize = r ? `${r.r2 - r.r1 + 1}R x ${r.c2 - r.c1 + 1}C` : undefined;
  updateFormulaBar();
}

void colName;
