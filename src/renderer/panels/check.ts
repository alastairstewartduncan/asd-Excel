// The Workbook Check pane.
import { checkWorkbook, fixFindings, KINDS, where, type Finding } from "../features/check";
import { activateSheet } from "../bookops";
import { scrollToCell } from "../grid/grid";
import { selectCell } from "../grid/select";
import * as ops from "../ops";
import { S } from "../state";
import { h, icon, toast } from "../ui/dom";
import { makePane, showPane } from "./pane";

let body: HTMLElement;

export function buildCheckPane(): HTMLElement {
  body = h("div", { class: "check-body" });
  return makePane("check", "Workbook Check", "ShieldCheck", [body], render);
}

export const openCheck = () => showPane("check");

function goTo(x: Finding) {
  const i = S.wb.sheets.findIndex((s) => s.id === x.sheetId);
  if (i < 0) return;
  activateSheet(i);
  selectCell(x.row, x.col);
  scrollToCell(x.row, x.col);
}

function fix(list: Finding[]) {
  const n = ops.tx("Workbook Check", () => fixFindings(S.wb, list));
  toast(`Fixed ${n} ${n === 1 ? "cell" : "cells"}. Press Ctrl+Z to go back.`, 4000);
  render();
}

function render() {
  const all = checkWorkbook(S.wb, S.settings.currencySymbol);
  const fixable = all.filter((x) => x.fix);
  body.replaceChildren(
    h("div", { class: "row gap" },
      h("strong", { class: "flex", id: "check-count" }, all.length ? `${all.length} ${all.length === 1 ? "thing" : "things"} to look at` : "No problems found"),
      h("button", { class: "btn", onclick: render }, "Check again")),
    ...(all.length ? [] : [h("p", { class: "muted" }, "Looked for errors, formulas that break the pattern, typed-over formulas, short totals, numbers stored as text and stray spaces.")]));
  for (const kind of Object.keys(KINDS) as Finding["kind"][]) {
    const list = all.filter((x) => x.kind === kind);
    if (!list.length) continue;
    const k = KINDS[kind];
    body.append(h("section", { class: "check-group", "data-kind": kind },
      h("div", { class: "check-title" }, h("strong", {}, k.title), h("span", { class: "muted" }, ` ${list.length}`)),
      h("p", { class: "muted small" }, k.why),
      ...list.slice(0, 50).map((x) => h("div", { class: "check-row" },
        h("button", { class: "check-go", title: "Go to the cell", onclick: () => goTo(x) }, h("strong", {}, where(S.wb, x)), h("span", {}, x.what)),
        x.fix ? h("button", { class: "icon-btn", title: x.fix.f !== undefined ? `${k.fix}: =${x.fix.f}` : k.fix, onclick: () => fix([x]) }, icon("Wrench", 14)) : null)),
      list.length > 50 ? h("p", { class: "muted small" }, `and ${list.length - 50} more`) : null,
      k.fix ? h("button", { class: "btn", onclick: () => fix(list) }, `${k.fix} (${list.length})`) : null));
  }
  if (fixable.length && new Set(fixable.map((x) => x.kind)).size > 1) body.append(h("button", { class: "btn primary", id: "check-fix-all", onclick: () => fix(fixable) }, `Fix all ${fixable.length}`));
}
