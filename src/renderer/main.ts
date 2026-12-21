// Renderer entry point: builds the window chrome and the grid and wires everything together.
import "./styles.css";
import { S } from "./state";
import { addr, normRange, type Range } from "./engine/address";
import { formatGeneralNumber } from "./engine/values";
import { h, icon, popupMenu, toast } from "./ui/dom";
import { buildRibbon, updateRibbon, loadSystemFonts } from "./ui/ribbon";
import { buildBackstage, openBackstage, closeBackstage } from "./ui/backstage";
import { buildSheetTabs, renderSheetTabs } from "./ui/sheettabs";
import { COMMANDS, handleShortcut, comboOf, run, setZoom } from "./commands";
import { buildAiPanel, updateProviderBadge, updateAiContext } from "./panels/ai";
import { createGrid, focusGrid, gridHooks, hitTest, pageRows, redraw, scrollToCell, scrollerEl, type Hit } from "./grid/grid";
import { buildCellEditor, buildFormulaBar, cancelEdit, commitEdit, editorHooks, isEditing, startEdit, updateFormulaBar } from "./grid/editor";
import { move, moveWithin, selectCell, selectRange } from "./grid/select";
import { initCharts } from "./features/charts";
import { initFilter } from "./features/filter";
import { initValidation } from "./features/validation";
import { buildPivotPane } from "./panels/pivot";
import { buildCheckPane } from "./panels/check";
import * as ops from "./ops";
import * as book from "./bookops";
import logoMark from "./assets/logo-mark.png";
import { MOBILE } from "./platform";
import { formatFromName } from "../shared/formats";
import { buildMobileBar, handleBack } from "./mobile";

async function boot() {
  S.settings = await window.api.getSettings();
  S.wb = book.blankWorkbook();
  book.wireWorkbook(S.wb);

  const app = document.getElementById("app")!;
  const ribbon = h("div", { class: "ribbon", id: "ribbon" });

  // ----- title bar with quick access toolbar -----
  const qat = h("div", { class: "qat" },
    ...["file.save", "edit.undo", "edit.redo", "file.print"].map((id) => {
      const c = COMMANDS.get(id)!;
      return h("button", { class: "qat-btn", "data-cmd": id, title: `${c.label}${c.shortcut ? ` (${c.shortcut})` : ""}`, onclick: () => run(id) }, icon(c.icon!, 15));
    }));
  const titlebar = MOBILE ? buildMobileBar() : h("header", { class: "titlebar" },
    h("img", { class: "logo", src: logoMark, alt: "", title: "A.S.D Excel" }),
    qat,
    h("div", { class: "title-text", id: "title-text" }),
    h("button", { class: "tell-me", title: "Search for commands (Ctrl+Shift+P)", onclick: () => run("view.palette") }, icon("Search", 14), h("span", {}, "Search"), h("kbd", {}, "Ctrl+Shift+P")),
    h("span", { class: "flex" }),
    h("button", { class: "title-btn accent", title: "AI Assistant (Ctrl+Shift+A)", onclick: () => run("ai.pane") }, icon("Sparkles", 15), h("span", {}, "AI")),
    h("div", { class: "user-badge", id: "user-badge", title: "Options", onclick: () => run("file.options") }));

  // ----- grid -----
  const gridHost = h("div", { class: "grid-host", id: "grid-host" });
  const gridInput = h("textarea", { id: "grid-input", class: "grid-input", "aria-label": "Spreadsheet", spellcheck: false, autocomplete: "off", tabindex: "0" }) as HTMLTextAreaElement;
  // On phones the on-screen keyboard only opens when typing in a cell, not just for selecting one.
  if (MOBILE) gridInput.setAttribute("inputmode", "none");
  gridHost.append(gridInput);
  const sheetArea = h("div", { class: "sheet-area" }, buildFormulaBar(), gridHost);

  // ----- status bar -----
  const zoomSlider = h("input", { type: "range", class: "zoom-slider", min: "10", max: "400", step: "5", value: "100", title: "Zoom" }) as HTMLInputElement;
  zoomSlider.addEventListener("input", () => setZoom(+zoomSlider.value / 100));
  const status = h("footer", { class: "statusbar" },
    h("span", { class: "st-item", id: "st-mode" }, "Ready"),
    h("span", { class: "st-item muted", id: "autosave-state" }),
    h("span", { class: "flex" }),
    h("span", { class: "st-stats", id: "st-stats", title: "Click a figure to copy it" }),
    h("button", { class: "st-icon", title: "Dark mode", onclick: () => run("view.dark") }, icon("Moon", 14)),
    h("button", { class: "st-icon", title: "Zoom out", onclick: () => run("view.zoomOut") }, icon("Minus", 14)),
    zoomSlider,
    h("button", { class: "st-icon", title: "Zoom in", onclick: () => run("view.zoomIn") }, icon("Plus", 14)),
    h("button", { class: "st-item st-btn zoom-pct", id: "st-zoom", title: "Zoom to 100%", onclick: () => run("view.zoom100") }));

  const workspace = h("main", { class: "workspace" }, sheetArea, buildPivotPane(), buildCheckPane(), buildAiPanel());
  // On phones the ribbon sits at the bottom, within reach of a thumb.
  if (MOBILE) app.append(titlebar, workspace, buildSheetTabs(), status, ribbon, buildBackstage());
  else app.append(titlebar, ribbon, workspace, buildSheetTabs(), status, buildBackstage());

  createGrid(gridHost);
  buildCellEditor(gridHost);
  initCharts(gridHost);
  initFilter();
  initValidation(gridHost);
  wireGridHooks();
  if (MOBILE) {
    document.body.classList.add("mobile");
    (await import("./grid/touch")).initTouch();
  }
  buildRibbon(ribbon, () => openBackstage());
  S.refresh = scheduleRefresh;
  (window as unknown as { asd: unknown }).asd = { S, run, ops, book, commands: COMMANDS, handleBack }; // handy for debugging and tests

  wireKeyboard(gridInput);
  wireClipboard(gridInput);

  window.api.onMenu(async (cmd) => {
    if (cmd === "saveAndClose" && (await book.saveWorkbook())) window.api.closeWindow();
  });
  window.api.onOpenPath((p) => book.openWorkbook(p));

  // Drag and drop files onto the window to open them.
  document.addEventListener("dragover", (e) => {
    if (e.dataTransfer?.types.includes("Files")) e.preventDefault();
  });
  document.addEventListener("drop", (e) => {
    const f = e.dataTransfer?.files?.[0];
    if (f && formatFromName(f.name)) {
      e.preventDefault();
      const path = window.api.pathForFile(f);
      if (path) book.openWorkbook(path);
    }
  });

  book.markDirty(false);
  refreshNow();
  focusGrid();
  loadSystemFonts();
  import("./features/updates").then((m) => m.initUpdates());
  updateProviderBadge();
  const splash = document.getElementById("splash");
  if (splash) {
    splash.classList.add("hide");
    setTimeout(() => splash.remove(), 700);
  }
  await book.checkRecovery();
}

// ---------- grid hooks ----------

function wireGridHooks() {
  editorHooks.commit = (row, col, text) => ops.commitInput(row, col, text);
  gridHooks.dblClick = (row, col) => {
    selectCell(row, col);
    startEdit(undefined, "edit");
  };
  gridHooks.fill = (from, to) => ops.fill(from, to);
  gridHooks.resize = (axis, indices, size) => ops.setSize(axis, indices, size);
  gridHooks.autofit = (axis, indices) => (axis === "col" ? ops.autofitCols(indices) : ops.autofitRows(indices));
  gridHooks.contextMenu = (e, hit) => contextMenu(e, hit);
  const prev = gridHooks.afterDraw;
  gridHooks.afterDraw = (v) => {
    prev(v);
    updateFormulaBar();
  };
  // Ctrl+click opens a link.
  scrollerEl().addEventListener("click", (e) => {
    if (!e.ctrlKey) return;
    const hit = hitTest(e.clientX, e.clientY);
    if (hit.area !== "cell") return;
    const link = S.wb.getCell(S.wb.sheet, hit.row, hit.col)?.link;
    if (!link) return;
    if (/^(https?:|mailto:)/i.test(link)) window.api.openExternal(link);
    else import("./grid/editor").then((m) => m.goToText(link.replace(/^#/, "")));
  });
}

function menuAt(x: number, y: number, items: Parameters<typeof popupMenu>[1]) {
  const anchor = h("div", { style: `position:fixed;left:${x}px;top:${y}px;width:0;height:0` });
  document.body.append(anchor);
  popupMenu(anchor, items, { className: "context" });
  anchor.remove();
}

function cmdItem(id: string, label?: string) {
  const c = COMMANDS.get(id)!;
  return { label: label ?? c.label, icon: c.icon, hint: c.shortcut, run: () => { run(id); focusGrid(); } };
}

function contextMenu(e: MouseEvent, hit: Hit) {
  const inSel = S.sel.ranges.some((r0) => {
    const r = normRange(r0);
    return hit.row >= r.r1 && hit.row <= r.r2 && hit.col >= r.c1 && hit.col <= r.c2;
  });
  if (!inSel) {
    if (hit.area === "col") selectRange({ r1: 0, c1: hit.col, r2: 1048575, c2: hit.col });
    else if (hit.area === "row") selectRange({ r1: hit.row, c1: 0, r2: hit.row, c2: 16383 });
    else if (hit.area === "cell") selectCell(hit.row, hit.col);
  }
  const clip = [cmdItem("edit.cut"), cmdItem("edit.copy"), cmdItem("edit.paste"), { label: "Paste special…", icon: "ClipboardList", run: () => run("edit.pasteSpecial") }];
  if (hit.area === "col") {
    menuAt(e.clientX, e.clientY, [...clip, "sep", cmdItem("cells.insertCols", "Insert"), cmdItem("cells.deleteCols", "Delete"), cmdItem("edit.clearContents"), "sep",
      cmdItem("fmt.cells"), cmdItem("cells.colWidth", "Column width…"), cmdItem("cells.autofitCol", "AutoFit"), cmdItem("cells.hideCols", "Hide"), cmdItem("cells.unhideCols", "Unhide")]);
  } else if (hit.area === "row") {
    menuAt(e.clientX, e.clientY, [...clip, "sep", cmdItem("cells.insertRows", "Insert"), cmdItem("cells.deleteRows", "Delete"), cmdItem("edit.clearContents"), "sep",
      cmdItem("fmt.cells"), cmdItem("cells.rowHeight", "Row height…"), cmdItem("cells.autofitRow", "AutoFit"), cmdItem("cells.hideRows", "Hide"), cmdItem("cells.unhideRows", "Unhide")]);
  } else {
    const cell = S.wb.getCell(S.wb.sheet, S.sel.active.row, S.sel.active.col);
    menuAt(e.clientX, e.clientY, [...clip, "sep",
      { label: "Insert…", icon: "Plus", run: () => run("cells.insert") },
      { label: "Delete…", icon: "Minus", run: () => run("cells.delete") },
      cmdItem("edit.clearContents"), "sep",
      { label: "Sort A to Z", icon: "ArrowDownAZ", run: () => run("data.sortAsc") },
      { label: "Sort Z to A", icon: "ArrowDownZA", run: () => run("data.sortDesc") },
      cmdItem("data.filter", S.wb.sheet.filter ? "Remove filter" : "Filter"), "sep",
      cmdItem("data.dropdown"),
      cmdItem("ins.note", cell?.note ? "Edit note" : "New note"),
      cmdItem("ins.link", cell?.link ? "Edit link" : "Link"),
      cmdItem("fmt.cells"),
      cmdItem("name.define"), "sep",
      cmdItem("ai.explain", "Explain this formula (AI)"),
      cmdItem("ai.analyse", "Analyse data (AI)")]);
  }
}

// ---------- keyboard ----------

function wireKeyboard(gridInput: HTMLTextAreaElement) {
  document.addEventListener("keydown", (e) => {
    if (document.body.classList.contains("show-backstage")) {
      if (e.key === "Escape") closeBackstage();
      return;
    }
    const t = e.target as HTMLElement;
    const inOtherField = t !== gridInput && t.matches?.("input, textarea, select, [contenteditable]");
    if (isEditing()) {
      // While editing only a few commands apply; the rest is typing.
      const combo = comboOf(e);
      if (combo === "ctrl+s") {
        e.preventDefault();
        if (commitEdit(0, 0)) run("file.save");
      }
      return;
    }
    if (inOtherField) {
      if (["ctrl+s", "ctrl+shift+p", "ctrl+shift+a", "f1"].includes(comboOf(e))) handleShortcut(e);
      return;
    }
    handleShortcut(e);
  }, true);

  gridInput.addEventListener("keydown", (e) => {
    if (e.defaultPrevented || isEditing()) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const shift = e.shiftKey;
    const k = e.key;
    const nav = (dr: number, dc: number) => {
      e.preventDefault();
      move(dr, dc, { extend: shift, jump: ctrl });
      scrollToCell(S.sel.active.row + 0, S.sel.active.col);
    };
    switch (k) {
      case "ArrowUp": return nav(-1, 0);
      case "ArrowDown": return nav(1, 0);
      case "ArrowLeft": return nav(0, -1);
      case "ArrowRight": return nav(0, 1);
      case "Enter":
        e.preventDefault();
        if (!moveWithin(shift ? -1 : 1, 0)) move(shift ? -1 : 1, 0);
        return scrollToCell(S.sel.active.row, S.sel.active.col);
      case "Tab":
        e.preventDefault();
        if (!moveWithin(0, shift ? -1 : 1)) move(0, shift ? -1 : 1);
        return scrollToCell(S.sel.active.row, S.sel.active.col);
      case "PageDown":
      case "PageUp":
        if (ctrl) return;
        e.preventDefault();
        move(pageRows(k === "PageDown" ? 1 : -1), 0, { extend: shift });
        return scrollToCell(S.sel.active.row, S.sel.active.col);
      case "Home": {
        e.preventDefault();
        const row = ctrl ? 0 : S.sel.active.row;
        if (shift) import("./grid/select").then((m) => m.extendTo(row, 0));
        else selectCell(row, 0);
        return scrollToCell(row, 0);
      }
      case "End": {
        if (!ctrl) return;
        e.preventDefault();
        const used = S.wb.used(S.wb.sheet);
        const row = Math.max(0, used.rows - 1), col = Math.max(0, used.cols - 1);
        if (shift) import("./grid/select").then((m) => m.extendTo(row, col));
        else selectCell(row, col);
        return scrollToCell(row, col);
      }
      case "F2":
        e.preventDefault();
        return startEdit(undefined, "edit");
      case "Delete":
        e.preventDefault();
        return ops.clear("contents");
      case "Backspace":
        e.preventDefault();
        return startEdit("", "enter");
      case "Escape":
        if (S.clip) {
          e.preventDefault();
          ops.cancelClipboard();
        }
        return;
      case "ContextMenu":
      case "F10":
        if (k === "F10" && !shift) return;
        e.preventDefault();
        {
          const a = S.sel.active;
          const rect = gridInput.parentElement!.getBoundingClientRect();
          const c = import("./grid/grid").then((m) => m.cellRect(a.row, a.col));
          c.then((r) => contextMenu(new MouseEvent("contextmenu", { clientX: rect.left + r.x + r.w / 2, clientY: rect.top + r.y + r.h / 2 }), { area: "cell", row: a.row, col: a.col }));
        }
        return;
    }
    if (ctrl && k === "Enter") return;
    // Typing a character starts editing with that character (AltGr gives ctrl+alt on Windows).
    const altGr = e.ctrlKey && e.altKey;
    if (k.length === 1 && (!ctrl || altGr) && !(e.altKey && !altGr)) {
      e.preventDefault();
      startEdit(k, "enter");
    }
  });
  // Characters from an input method (e.g. accents) arrive as input events.
  gridInput.addEventListener("input", () => {
    const v = gridInput.value;
    gridInput.value = "";
    if (v && !isEditing()) startEdit(v, "enter");
  });
  gridInput.addEventListener("blur", () => {
    gridInput.value = "";
  });
}

function wireClipboard(gridInput: HTMLTextAreaElement) {
  const onGrid = () => document.activeElement === gridInput && !isEditing();
  document.addEventListener("copy", (e) => {
    if (onGrid()) ops.copySelection(false, e);
  });
  document.addEventListener("cut", (e) => {
    if (onGrid()) ops.copySelection(true, e);
  });
  document.addEventListener("paste", (e) => {
    if (onGrid()) {
      e.preventDefault();
      ops.paste("all", e);
    }
  });
}

// ---------- refresh ----------

let refreshQueued = false;
function scheduleRefresh() {
  if (refreshQueued) return;
  refreshQueued = true;
  requestAnimationFrame(() => {
    refreshQueued = false;
    refreshNow();
  });
}

function fmtStat(n: number) {
  if (Math.abs(n) >= 1e15 || (Math.abs(n) < 1e-9 && n !== 0)) return formatGeneralNumber(n);
  return n.toLocaleString("en-GB", { maximumFractionDigits: 10 });
}

function refreshNow() {
  document.body.classList.toggle("dark", S.settings.darkMode);
  document.body.classList.toggle("hide-formula-bar", !S.showFormulaBar);
  document.getElementById("title-text")!.textContent = `${S.file.name}${S.dirty ? "" : " · Saved"}`;
  document.title = `${S.file.name} – A.S.D Excel`;
  const initials = (S.settings.authorName || "?").split(/\s+/).map((p) => p[0]).join("").slice(0, 2).toUpperCase();
  document.getElementById("user-badge")!.textContent = initials;

  // Status bar
  const editing = isEditing();
  const mode = document.getElementById("st-mode")!;
  mode.textContent = editing ? (document.body.classList.contains("pointing") ? "Point" : "Edit") : S.clip ? (S.clip.cut ? "Select destination and press Enter or choose Paste" : "Select destination and press Enter or choose Paste") : "Ready";
  const stats = document.getElementById("st-stats")!;
  stats.innerHTML = "";
  const s = ops.selectionStats();
  if (s && s.count > 1) {
    const item = (label: string, v: number | string) => h("button", { class: "st-btn", onclick: () => { navigator.clipboard.writeText(String(v)); toast(`Copied ${label.toLowerCase()}`); } }, `${label}: ${typeof v === "number" ? fmtStat(v) : v}`);
    if (s.numCount) stats.append(item("Average", s.avg));
    stats.append(item("Count", s.count));
    if (s.numCount) stats.append(item("Sum", s.sum));
  }
  document.getElementById("st-zoom")!.textContent = `${Math.round(S.zoom * 100)}%`;
  (document.querySelector(".zoom-slider") as HTMLInputElement).value = String(Math.round(S.zoom * 100));
  const as = document.getElementById("autosave-state");
  if (as && S.dirty) as.textContent = S.settings.autosave && S.file.path && S.file.format === "xlsx" && !S.file.lost?.length ? "AutoSave on" : "";

  updateRibbon();
  updateFormulaBar();
  renderSheetTabs();
  updateAiContext();
  redraw();
}

// Keep the hidden keyboard box focused when clicking empty chrome.
document.addEventListener("mouseup", (e) => {
  const t = e.target as HTMLElement;
  if (t.closest("input, textarea, select, .overlay, .popup, .side-pane, .backstage, .combo-list, .chart-box, .sheet-rename")) return;
  if (!isEditing() && !document.querySelector(".overlay") && !getSelection()?.toString()) setTimeout(() => {
    if (!document.querySelector(".overlay, .popup") && !isEditing() && !(document.activeElement as HTMLElement)?.matches?.("input, textarea:not(#grid-input), select")) focusGrid();
  }, 0);
});

// Toolbar buttons must not steal focus (and end an edit).
document.addEventListener("mousedown", (e) => {
  const t = e.target as HTMLElement;
  if (t.closest(".ribbon button, .qat button, .statusbar button, .popup button, .sheet-tabs button") && !t.closest("input, select, textarea")) e.preventDefault();
}, true);

void addr;
void cancelEdit;
void ({} as Range);

boot().catch((err) => {
  document.body.innerHTML = `<pre style="padding:20px;color:#b00">Startup failed:\n${String(err?.stack ?? err)}</pre>`;
});
