// AutoFilter: drop-down buttons on a table's header row to sort and hide rows by value.
import { formatValue } from "../engine/format";
import { normRange } from "../engine/address";
import type { Sheet } from "../engine/workbook";
import { S, curRange } from "../state";
import { h, icon, toast } from "../ui/dom";
import { currentRegion } from "../grid/select";
import { gridHooks } from "../grid/grid";
import * as ops from "../ops";

const BLANK = "(Blanks)";

function cellText(sh: Sheet, row: number, col: number) {
  const v = S.wb.value(sh, row, col);
  if (v === null || v === "") return BLANK;
  return formatValue(v, S.wb.getCell(sh, row, col)?.s?.numFmt).text;
}

/** Re-applies the filter's hidden values to the sheet's rows. */
export function applyFilter(sh: Sheet) {
  const f = sh.filter;
  if (!f) return;
  const used = S.wb.used(sh);
  const last = Math.max(f.range.r2, used.rows - 1);
  // Grow the table down to include rows typed directly below it.
  let r2 = f.range.r2;
  while (r2 < last) {
    let any = false;
    for (let c = f.range.c1; c <= f.range.c2 && !any; c++) if (S.wb.getCell(sh, r2 + 1, c)) any = true;
    if (!any) break;
    r2++;
  }
  f.range = { ...f.range, r2 };
  for (let r = f.range.r1 + 1; r <= f.range.r2; r++) {
    let hide = false;
    for (const [c, vals] of Object.entries(f.hidden)) {
      if (vals.length && vals.includes(cellText(sh, r, +c))) {
        hide = true;
        break;
      }
    }
    if (hide) sh.hiddenRows.add(r);
    else sh.hiddenRows.delete(r);
  }
}

export function toggleFilter() {
  const sh = S.wb.sheet;
  if (sh.filter) {
    const f = sh.filter;
    ops.tx("Remove Filter", () => {
      for (let r = f.range.r1 + 1; r <= f.range.r2; r++) sh.hiddenRows.delete(r);
      sh.filter = undefined;
    });
    return;
  }
  const sel = normRange(curRange());
  const r = sel.r1 !== sel.r2 || sel.c1 !== sel.c2 ? ops.selectedRanges()[0] : currentRegion(sel.r1, sel.c1);
  if (!r || (r.r1 === r.r2 && r.c1 === r.c2 && !S.wb.getCell(sh, r.r1, r.c1))) {
    toast("Select a cell in your table first, then choose Filter.");
    return;
  }
  ops.tx("Filter", () => {
    sh.filter = { range: { ...r }, hidden: {} };
  });
}

export function clearFilters() {
  const sh = S.wb.sheet;
  if (!sh.filter) return;
  ops.tx("Clear Filters", () => {
    sh.filter!.hidden = {};
    sh.filter!.sort = undefined;
    applyFilter(sh);
  });
}

export function initFilter() {
  gridHooks.filterMenu = (col, at) => openFilterMenu(col, at);
}

function openFilterMenu(col: number, at: { x: number; y: number }) {
  const sh = S.wb.sheet;
  const f = sh.filter;
  if (!f) return;
  document.querySelectorAll(".popup").forEach((p) => p.remove());
  // Values shown in this column (taking the other columns' filters into account, like Excel).
  const counts = new Map<string, number>();
  const nums = new Map<string, number>();
  for (let r = f.range.r1 + 1; r <= f.range.r2; r++) {
    let hiddenByOther = false;
    for (const [c, vals] of Object.entries(f.hidden)) {
      if (+c !== col && vals.includes(cellText(sh, r, +c))) hiddenByOther = true;
    }
    if (hiddenByOther) continue;
    const t = cellText(sh, r, col);
    counts.set(t, (counts.get(t) ?? 0) + 1);
    const v = S.wb.value(sh, r, col);
    if (typeof v === "number") nums.set(t, v);
  }
  const values = [...counts.keys()].sort((a, b) => {
    if (a === BLANK) return 1;
    if (b === BLANK) return -1;
    const na = nums.get(a), nb = nums.get(b);
    if (na !== undefined && nb !== undefined) return na - nb;
    if (na !== undefined) return -1;
    if (nb !== undefined) return 1;
    return a.localeCompare(b, "en-GB", { numeric: true, sensitivity: "base" });
  });
  const hidden = new Set(f.hidden[col] ?? []);
  const checks = new Map<string, HTMLInputElement>();
  const search = h("input", { class: "input", placeholder: "Search", style: "width:100%" }) as HTMLInputElement;
  const all = h("input", { type: "checkbox", checked: hidden.size === 0 }) as HTMLInputElement;
  const list = h("div", { class: "filter-list" },
    h("label", { class: "check" }, all, h("strong", {}, "(Select all)")),
    ...values.map((v) => {
      const cb = h("input", { type: "checkbox", checked: !hidden.has(v) }) as HTMLInputElement;
      checks.set(v, cb);
      cb.addEventListener("change", () => (all.checked = [...checks.values()].every((c) => c.checked)));
      return h("label", { class: "check", "data-v": v.toLowerCase() }, cb, h("span", {}, v));
    }));
  all.addEventListener("change", () => checks.forEach((c, v) => {
    const row = c.parentElement as HTMLElement;
    if (row.style.display !== "none" || !search.value) c.checked = all.checked;
    void v;
  }));
  search.addEventListener("input", () => {
    const q = search.value.trim().toLowerCase();
    checks.forEach((c) => {
      const row = c.parentElement as HTMLElement;
      row.style.display = !q || row.dataset.v!.includes(q) ? "" : "none";
    });
  });
  const close = () => menu.remove();
  const sort = (desc: boolean) => {
    close();
    ops.tx(desc ? "Sort Descending" : "Sort Ascending", () => {
      S.wb.sortRange(sh, f.range, [{ col, desc }], true);
      f.sort = { col, desc };
      applyFilter(sh);
    });
  };
  const ok = () => {
    const q = search.value.trim();
    const hide: string[] = [];
    checks.forEach((c, v) => {
      const visible = (c.parentElement as HTMLElement).style.display !== "none";
      // With a search, Excel keeps only the matching ticked items.
      if (!c.checked || (q && !visible)) hide.push(v);
    });
    close();
    ops.tx("Filter", () => {
      if (hide.length) f.hidden[col] = hide;
      else delete f.hidden[col];
      applyFilter(sh);
    });
  };
  const menu = h("div", { class: "popup filter-menu", role: "dialog" },
    h("button", { class: "popup-item", onclick: () => sort(false) }, icon("ArrowDownAZ", 16), h("span", { class: "popup-label" }, "Sort smallest to largest / A to Z")),
    h("button", { class: "popup-item", onclick: () => sort(true) }, icon("ArrowDownZA", 16), h("span", { class: "popup-label" }, "Sort largest to smallest / Z to A")),
    h("div", { class: "popup-sep" }),
    h("button", { class: "popup-item", disabled: !hidden.size, onclick: () => { close(); ops.tx("Clear Filter", () => { delete f.hidden[col]; applyFilter(sh); }); } }, icon("FilterX", 16), h("span", { class: "popup-label" }, "Clear filter from this column")),
    h("div", { style: "padding:6px 8px 0" }, search),
    list,
    h("div", { class: "row gap", style: "justify-content:flex-end;padding:8px" },
      h("button", { class: "btn", onclick: close }, "Cancel"),
      h("button", { class: "btn primary", onclick: ok }, "OK")));
  document.body.append(menu);
  const mr = menu.getBoundingClientRect();
  menu.style.left = `${Math.max(4, Math.min(at.x, window.innerWidth - mr.width - 8))}px`;
  menu.style.top = `${Math.min(at.y + 2, window.innerHeight - mr.height - 8)}px`;
  setTimeout(() => search.focus(), 0);
  menu.addEventListener("keydown", (e) => {
    if (e.key === "Escape") close();
    else if (e.key === "Enter") ok();
    e.stopPropagation();
  });
  const off = (e: MouseEvent) => {
    if (!menu.contains(e.target as Node)) {
      close();
      document.removeEventListener("mousedown", off, true);
    }
  };
  setTimeout(() => document.addEventListener("mousedown", off, true), 0);
}
