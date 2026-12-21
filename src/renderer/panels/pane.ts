// The shared frame of the panes at the side of the sheet (one is open at a time).
import { S } from "../state";
import { h, icon } from "../ui/dom";

const panes = new Map<string, { el: HTMLElement; onShow: () => void }>();

export function makePane(id: string, title: string, ic: string, body: HTMLElement[], onShow: () => void): HTMLElement {
  const el = h("aside", { class: "side-pane tool-pane", id: `${id}-pane`, "aria-label": title },
    h("div", { class: "pane-head" }, icon(ic, 16), h("span", {}, title), h("span", { class: "flex" }),
      h("button", { class: "icon-btn", title: "Close", onclick: () => showPane(null) }, icon("X", 15))),
    h("div", { class: "pane-body" }, ...body));
  panes.set(id, { el, onShow });
  return el;
}

export const paneOpen = (id: string) => !!panes.get(id)?.el.classList.contains("open");

export function showPane(id: string | null) {
  // The AI pane has its own switch.
  if (id) document.body.classList.remove("show-ai");
  for (const [k, p] of panes) p.el.classList.toggle("open", k === id);
  if (id) panes.get(id)?.onShow();
  S.refresh();
}
