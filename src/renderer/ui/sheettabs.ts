// The sheet tabs along the bottom: switch, add, rename, reorder by dragging, colour and delete.
import { S } from "../state";
import { h, icon, popupMenu } from "./dom";
import * as book from "../bookops";

let bar: HTMLElement;
let list: HTMLElement;

const TAB_COLOURS = ["#c00000", "#ff0000", "#ffc000", "#ffff00", "#92d050", "#00b050", "#00b0f0", "#0070c0", "#002060", "#7030a0", "#107c41", "#7f7f7f"];

export function buildSheetTabs(): HTMLElement {
  list = h("div", { class: "sheet-list" });
  list.addEventListener("wheel", (e) => {
    list.scrollLeft += e.deltaY || e.deltaX;
  }, { passive: true });
  bar = h("div", { class: "sheet-tabs" },
    h("button", { class: "st-icon", title: "Previous sheet (Ctrl+PgUp)", onclick: () => go(-1) }, icon("ChevronLeft", 14)),
    h("button", { class: "st-icon", title: "Next sheet (Ctrl+PgDn)", onclick: () => go(1) }, icon("ChevronRight", 14)),
    list,
    h("button", { class: "sheet-add", title: "New sheet (Shift+F11)", onclick: () => book.insertSheet() }, icon("Plus", 15)));
  return bar;
}

function go(dir: number) {
  book.activateSheet(book.nextSheet(S.wb.active, dir));
}

let rendered = "";

export function renderSheetTabs() {
  if (!list) return;
  const sig = JSON.stringify([S.wb.active, S.wb.sheets.map((s) => [s.id, s.name, s.tabColor, s.hidden])]);
  if (sig === rendered) return;
  rendered = sig;
  list.innerHTML = "";
  S.wb.sheets.forEach((sh, i) => {
    const tab = h("button", {
      class: "sheet-tab" + (i === S.wb.active ? " active" : ""),
      draggable: "true",
      title: sh.name,
      style: sh.tabColor ? `--tab-color:${sh.tabColor}` : undefined,
      onclick: () => book.activateSheet(i),
      ondblclick: () => inlineRename(tab, i),
    }, sh.name);
    if (sh.tabColor) tab.classList.add("colored");
    // Kept in the list, so that tab numbers stay the sheet numbers.
    if (sh.hidden) tab.style.display = "none";
    tab.addEventListener("contextmenu", (e) => {
      e.preventDefault();
      book.activateSheet(i);
      popupMenu(tab, [
        { label: "Insert sheet", icon: "FilePlus2", run: () => book.insertSheet() },
        { label: "Rename", icon: "PenLine", run: () => inlineRename(list.children[i] as HTMLElement, i) },
        { label: "Duplicate", icon: "Copy", run: () => book.duplicateSheet(i) },
        { label: "Move left", icon: "ArrowLeft", run: () => { const to = book.nextSheet(i, -1); if (to < i) book.moveSheet(i, to); } },
        { label: "Move right", icon: "ArrowRight", run: () => { const to = book.nextSheet(i, 1); if (to > i) book.moveSheet(i, to); } },
        { label: "Hide", icon: "EyeOff", run: () => book.hideSheet(i) },
        ...(S.wb.sheets.some((s) => s.hidden === "hidden") ? [{ label: "Unhide…", icon: "Eye", run: () => book.unhideSheets() }] : []),
        h("div", { class: "swatches tab-swatches" },
          h("button", { class: "swatch none", title: "No colour", onclick: () => { document.querySelectorAll(".popup").forEach((p) => p.remove()); book.setTabColor(i, undefined); } }),
          ...TAB_COLOURS.map((c) => h("button", { class: "swatch", style: `background:${c}`, title: "Tab colour", onclick: () => { document.querySelectorAll(".popup").forEach((p) => p.remove()); book.setTabColor(i, c); } }))),
        "sep",
        { label: "Delete", icon: "Trash2", run: () => book.deleteSheet(i) },
      ]);
    });
    tab.addEventListener("dragstart", (e) => {
      e.dataTransfer!.setData("text/x-sheet", String(i));
      e.dataTransfer!.effectAllowed = "move";
    });
    tab.addEventListener("dragover", (e) => {
      if (e.dataTransfer?.types.includes("text/x-sheet")) {
        e.preventDefault();
        tab.classList.add("drop");
      }
    });
    tab.addEventListener("dragleave", () => tab.classList.remove("drop"));
    tab.addEventListener("drop", (e) => {
      e.preventDefault();
      e.stopPropagation();
      tab.classList.remove("drop");
      const from = +(e.dataTransfer!.getData("text/x-sheet") || -1);
      if (from >= 0 && from !== i) book.moveSheet(from, i);
    });
    list.append(tab);
  });
  (list.children[S.wb.active] as HTMLElement | undefined)?.scrollIntoView({ block: "nearest", inline: "nearest" });
}

function inlineRename(tab: HTMLElement, i: number) {
  const sh = S.wb.sheets[i];
  const input = h("input", { class: "sheet-rename", value: sh.name, maxlength: "31" }) as HTMLInputElement;
  tab.replaceChildren(input);
  input.focus();
  input.select();
  let done = false;
  const finish = (save: boolean) => {
    if (done) return;
    done = true;
    rendered = "";
    if (save && input.value.trim() && input.value.trim() !== sh.name) {
      if (!book.renameSheet(i, input.value.trim())) renderSheetTabs();
    } else renderSheetTabs();
    import("../grid/grid").then((m) => m.focusGrid());
  };
  input.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Enter") finish(true);
    else if (e.key === "Escape") finish(false);
  });
  input.addEventListener("blur", () => finish(true));
  input.addEventListener("click", (e) => e.stopPropagation());
}
