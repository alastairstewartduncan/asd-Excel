// Phone layout pieces: the top app bar, its overflow menu and the Android back button.
import { showPane } from "./panels/pane";
import { S } from "./state";
import { COMMANDS, run } from "./commands";
import { h, icon, popupMenu } from "./ui/dom";
import { openBackstage, closeBackstage } from "./ui/backstage";
import { toggleAiPane } from "./panels/ai";
import { cancelEdit, isEditing } from "./grid/editor";
import { focusGrid } from "./grid/grid";

function barButton(id: string, ico?: string, label?: string) {
  const c = COMMANDS.get(id)!;
  return h("button", { class: "qat-btn", "data-cmd": id, title: label ?? c.label, "aria-label": label ?? c.label, onclick: () => run(id) }, icon(ico ?? c.icon ?? "Square", 20));
}

function menuItem(id: string, label?: string) {
  const c = COMMANDS.get(id)!;
  return { label: label ?? c.label.replace(/…$/, ""), icon: c.icon, checked: c.active?.(), run: () => run(id) };
}

/** The green bar at the top on phones: File menu, file name, undo/redo, save, AI and more. */
export function buildMobileBar(): HTMLElement {
  const more: HTMLButtonElement = h("button", { class: "qat-btn", title: "More", "aria-label": "More", onclick: () => popupMenu(more, [
    menuItem("file.share"),
    menuItem("file.saveAs", "Save as"),
    menuItem("file.print", "Print or save as PDF"),
    "sep",
    menuItem("edit.find", "Find"),
    menuItem("edit.replace", "Replace"),
    menuItem("edit.goto", "Go to"),
    menuItem("view.palette", "Search commands"),
    "sep",
    menuItem("view.formulaBar", "Formula bar"),
    menuItem("view.freeze", "Freeze panes"),
    menuItem("view.dark"),
    menuItem("view.fullscreen"),
    "sep",
    menuItem("file.options", "Settings"),
    menuItem("help.updates", "Check for updates"),
    menuItem("help.about", "About"),
  ], { className: "mobile-menu" }) }, icon("EllipsisVertical", 20));
  return h("header", { class: "titlebar mobile-bar" },
    h("button", { class: "qat-btn", title: "File", "aria-label": "File", onclick: () => openBackstage() }, icon("Menu", 22)),
    h("div", { class: "title-text", id: "title-text", onclick: () => openBackstage() }),
    h("span", { class: "flex" }),
    barButton("edit.undo"),
    barButton("edit.redo"),
    barButton("file.save"),
    h("button", { class: "qat-btn accent", title: "AI Assistant", "aria-label": "AI Assistant", onclick: () => run("ai.pane") }, icon("Sparkles", 20)),
    more,
    // Kept for the shared refresh code, which writes the author's initials here.
    h("div", { class: "user-badge hidden", id: "user-badge" }));
}

/** Android's back button: closes whatever is on top. Returns false when there was nothing to close. */
export function handleBack(): boolean {
  const popup = document.querySelector(".popup, .combo-list");
  if (popup) {
    popup.remove();
    return true;
  }
  if (document.querySelector(".overlay")) {
    // Dialogs and the command palette close on Escape.
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
    (document.activeElement as HTMLElement | null)?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
    return true;
  }
  if (document.body.classList.contains("show-backstage")) {
    closeBackstage();
    return true;
  }
  if (document.body.classList.contains("show-ai")) {
    toggleAiPane(false);
    return true;
  }
  if (document.querySelector(".tool-pane.open")) {
    showPane(null);
    return true;
  }
  if (isEditing()) {
    cancelEdit();
    focusGrid();
    return true;
  }
  if (S.clip) {
    S.clip = null;
    S.refresh();
    return true;
  }
  return false;
}
