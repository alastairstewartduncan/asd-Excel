// Command palette (Ctrl+Shift+P): search every command by name.
import { COMMANDS, run } from "../commands";
import { h, icon } from "./dom";

function score(label: string, q: string): number {
  const l = label.toLowerCase();
  if (!q) return 1;
  if (l.startsWith(q)) return 100 - l.length / 100;
  const idx = l.indexOf(q);
  if (idx >= 0) return 50 - idx;
  // Subsequence match.
  let i = 0;
  for (const ch of l) if (ch === q[i]) i++;
  return i === q.length ? 10 : -1;
}

export function openPalette() {
  if (document.querySelector(".palette")) return;
  const input = h("input", { class: "palette-input", placeholder: "Type a command…", spellcheck: false });
  const list = h("div", { class: "palette-list", role: "listbox" });
  let items: string[] = [];
  let sel = 0;
  const all = [...COMMANDS.values()].filter((c) => !c.hidden && (!c.enabled || c.enabled()));
  const render = () => {
    const q = input.value.trim().toLowerCase();
    const ranked = all
      .map((c) => ({ c, s: Math.max(score(c.label, q), score(`${c.group} ${c.label}`, q) - 5) }))
      .filter((x) => x.s >= 0)
      .sort((a, b) => b.s - a.s)
      .slice(0, 50);
    items = ranked.map((x) => x.c.id);
    sel = Math.min(sel, Math.max(0, items.length - 1));
    list.innerHTML = "";
    ranked.forEach(({ c }, i) => {
      list.append(
        h("div", { class: "palette-item" + (i === sel ? " sel" : ""), role: "option", onmousedown: (e: MouseEvent) => { e.preventDefault(); choose(i); } },
          icon(c.icon ?? "ChevronRight", 16), h("span", { class: "flex" }, c.label), h("span", { class: "muted small" }, c.group), c.shortcut ? h("kbd", {}, c.shortcut) : null),
      );
    });
    list.querySelector(".sel")?.scrollIntoView({ block: "nearest" });
  };
  const close = () => overlay.remove();
  const choose = (i: number) => {
    const id = items[i];
    close();
    if (id) setTimeout(() => run(id), 0);
  };
  input.addEventListener("input", () => { sel = 0; render(); });
  input.addEventListener("keydown", (e) => {
    if (e.key === "ArrowDown") { sel = Math.min(items.length - 1, sel + 1); render(); e.preventDefault(); }
    else if (e.key === "ArrowUp") { sel = Math.max(0, sel - 1); render(); e.preventDefault(); }
    else if (e.key === "Enter") { e.preventDefault(); choose(sel); }
    else if (e.key === "Escape") { e.preventDefault(); close(); }
  });
  const overlay = h("div", { class: "overlay palette-overlay", onmousedown: (e: MouseEvent) => e.target === overlay && close() },
    h("div", { class: "palette" }, input, list));
  document.body.append(overlay);
  render();
  input.focus();
}
