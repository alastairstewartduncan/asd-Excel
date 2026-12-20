// Tiny DOM helpers: element builder, icons, dialogs and toasts.
import { createElement, icons } from "lucide";

type Child = Node | string | null | undefined | false;
type Attrs = Record<string, unknown> & { class?: string; style?: string };

export function h<K extends keyof HTMLElementTagNameMap>(tag: K, attrs: Attrs = {}, ...children: (Child | Child[])[]): HTMLElementTagNameMap[K] {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v === undefined || v === null || v === false) continue;
    if (k.startsWith("on") && typeof v === "function") {
      el.addEventListener(k.slice(2).toLowerCase(), v as EventListener);
    } else if (k === "class") el.className = String(v);
    else if (k === "style") el.setAttribute("style", String(v));
    else if (k in el && typeof v !== "string") (el as unknown as Record<string, unknown>)[k] = v;
    else el.setAttribute(k, v === true ? "" : String(v));
  }
  for (const c of children.flat()) {
    if (c === null || c === undefined || c === false) continue;
    el.append(typeof c === "string" ? document.createTextNode(c) : c);
  }
  return el;
}

export function icon(name: string, size = 16): SVGElement {
  const def = (icons as Record<string, unknown>)[name] ?? icons.Square;
  const svg = createElement(def as Parameters<typeof createElement>[0]);
  svg.setAttribute("width", String(size));
  svg.setAttribute("height", String(size));
  svg.setAttribute("stroke-width", "1.75");
  svg.classList.add("ico");
  return svg;
}

// ---------- modal dialogs ----------

export interface DialogButton {
  label: string;
  value: string;
  primary?: boolean;
}

export interface DialogHandle {
  el: HTMLElement;
  body: HTMLElement;
  close: (value?: string) => void;
  result: Promise<string>;
}

export function openDialog(title: string, body: HTMLElement | HTMLElement[], buttons: DialogButton[] = [{ label: "Close", value: "close", primary: true }], opts: { width?: number; onButton?: (v: string) => boolean | void } = {}): DialogHandle {
  let resolve!: (v: string) => void;
  const result = new Promise<string>((r) => (resolve = r));
  const bodyEl = h("div", { class: "dlg-body" }, ...(Array.isArray(body) ? body : [body]));
  const prev = document.activeElement as HTMLElement | null;
  const close = (value = "cancel") => {
    overlay.remove();
    document.removeEventListener("keydown", onKey, true);
    prev?.focus?.();
    resolve(value);
  };
  const onKey = (e: KeyboardEvent) => {
    if (e.key === "Escape") {
      e.stopPropagation();
      close("cancel");
    } else if (e.key === "Enter" && !(e.target instanceof HTMLTextAreaElement) && !(e.target instanceof HTMLButtonElement)) {
      const primary = buttons.find((b) => b.primary);
      if (primary) {
        e.preventDefault();
        click(primary.value);
      }
    }
  };
  const click = (v: string) => {
    if (opts.onButton && opts.onButton(v) === false) return;
    close(v);
  };
  const dlg = h(
    "div",
    { class: "dlg", role: "dialog", "aria-modal": "true", style: opts.width ? `width:${opts.width}px` : undefined },
    h("div", { class: "dlg-title" }, h("span", {}, title), h("button", { class: "dlg-x", title: "Close", onclick: () => close("cancel") }, icon("X", 16))),
    bodyEl,
    buttons.length
      ? h("div", { class: "dlg-buttons" }, ...buttons.map((b) => h("button", { class: b.primary ? "btn primary" : "btn", onclick: () => click(b.value) }, b.label)))
      : null,
  );
  const overlay = h("div", { class: "overlay", onmousedown: (e: MouseEvent) => e.target === overlay && close("cancel") }, dlg);
  document.body.append(overlay);
  document.addEventListener("keydown", onKey, true);
  setTimeout(() => (bodyEl.querySelector("input,select,textarea,button") as HTMLElement | null)?.focus(), 0);
  return { el: dlg, body: bodyEl, close, result };
}

export async function prompt(title: string, label: string, value = "", placeholder = ""): Promise<string | null> {
  const input = h("input", { class: "input", value, placeholder, style: "width:100%" });
  const d = openDialog(title, [h("label", { class: "field" }, h("span", {}, label), input)], [
    { label: "Cancel", value: "cancel" },
    { label: "OK", value: "ok", primary: true },
  ]);
  setTimeout(() => input.select(), 0);
  return (await d.result) === "ok" ? input.value : null;
}

export async function confirmBox(title: string, message: string, ok = "OK"): Promise<boolean> {
  const d = openDialog(title, h("p", {}, message), [
    { label: "Cancel", value: "cancel" },
    { label: ok, value: "ok", primary: true },
  ], { width: 420 });
  return (await d.result) === "ok";
}

export function alertBox(title: string, message: string | HTMLElement) {
  return openDialog(title, typeof message === "string" ? h("p", { style: "white-space:pre-wrap" }, message) : message, undefined, { width: 460 }).result;
}

let toastTimer: number | undefined;
export function toast(message: string, ms = 2600) {
  let el = document.getElementById("toast");
  if (!el) {
    el = h("div", { id: "toast", class: "toast", role: "status" });
    document.body.append(el);
  }
  el.textContent = message;
  el.classList.add("show");
  clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => el!.classList.remove("show"), ms);
}

/** A dropdown menu anchored to an element. */
export function popupMenu(anchor: HTMLElement, items: ({ label: string; icon?: string; run: () => void; checked?: boolean; hint?: string } | "sep" | HTMLElement)[], opts: { className?: string } = {}) {
  document.querySelectorAll(".popup").forEach((p) => p.remove());
  const menu = h("div", { class: `popup ${opts.className ?? ""}`, role: "menu" });
  for (const it of items) {
    if (it === "sep") menu.append(h("div", { class: "popup-sep" }));
    else if (it instanceof HTMLElement) menu.append(it);
    else
      menu.append(
        h(
          "button",
          { class: "popup-item" + (it.checked ? " checked" : ""), role: "menuitem", onclick: () => { menu.remove(); it.run(); } },
          it.icon ? icon(it.icon, 16) : h("span", { class: "ico-space" }),
          h("span", { class: "popup-label" }, it.label),
          it.hint ? h("span", { class: "popup-hint" }, it.hint) : null,
        ),
      );
  }
  document.body.append(menu);
  const r = anchor.getBoundingClientRect();
  const mr = menu.getBoundingClientRect();
  menu.style.left = Math.min(r.left, window.innerWidth - mr.width - 8) + "px";
  menu.style.top = Math.min(r.bottom + 2, window.innerHeight - mr.height - 8) + "px";
  const off = (e: MouseEvent) => {
    if (!menu.contains(e.target as Node)) {
      menu.remove();
      document.removeEventListener("mousedown", off, true);
    }
  };
  setTimeout(() => document.addEventListener("mousedown", off, true), 0);
  return menu;
}
