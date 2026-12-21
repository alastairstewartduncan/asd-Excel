// Drop-down lists and data rules on screen: the list itself, the Data Validation dialog and refusing entries.
import { addr, rangeAddr } from "../engine/address";
import { formatValue } from "../engine/format";
import { parseFormula } from "../engine/parser";
import { uid, type Cell, type Validation, type ValidationOp } from "../engine/workbook";
import { cellRect, gridHooks, hostEl, listButtonRect } from "../grid/grid";
import { isEditing } from "../grid/editor";
import * as ops from "../ops";
import { S } from "../state";
import { alertBox, confirmBox, h, openDialog, toast } from "../ui/dom";
import { accepts, describeValidation, listChoices, ranges, validationAt } from "./rules";

const field = (label: string, control: HTMLElement) => h("label", { class: "field" }, h("span", {}, label), control);

/** Opens the list of choices for the active cell. */
export function openList() {
  const sh = S.wb.sheet;
  const { row, col } = S.sel.active;
  const rule = validationAt(sh, row, col);
  if (rule?.type !== "list") return;
  document.querySelectorAll(".popup").forEach((p) => p.remove());
  const choices = listChoices(S.wb, sh, rule, row, col);
  const now = formatValue(S.wb.value(sh, row, col), S.wb.numFmt(sh, row, col)).text;
  let at = Math.max(0, choices.findIndex((c) => c.text === now));
  let shown = choices;
  const list = h("div", { class: "pick-list", role: "listbox" });
  const search = h("input", { class: "input", placeholder: "Search", "aria-label": "Search the list" }) as HTMLInputElement;
  const menu = h("div", { class: "popup pick-menu", role: "dialog" }, choices.length > 8 ? search : null, list);
  const close = () => {
    menu.remove();
    document.removeEventListener("mousedown", off, true);
    document.removeEventListener("keydown", onKey, true);
  };
  const pick = (i: number) => {
    const c = shown[i];
    close();
    if (c) ops.tx("Pick From List", () => S.wb.setContent(sh, row, col, c.value));
  };
  const render = () => {
    list.replaceChildren(...shown.map((c, i) => h("button", { class: `popup-item${i === at ? " active" : ""}`, role: "option", onclick: () => pick(i) }, c.text)));
    if (!shown.length) list.append(h("div", { class: "muted small pick-empty" }, choices.length ? "No matches" : "The list is empty"));
    list.children[at]?.scrollIntoView({ block: "nearest" });
  };
  search.addEventListener("input", () => {
    const q = search.value.trim().toLowerCase();
    shown = choices.filter((c) => c.text.toLowerCase().includes(q));
    at = 0;
    render();
  });
  const onKey = (e: KeyboardEvent) => {
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      at = Math.max(0, Math.min(shown.length - 1, at + (e.key === "ArrowDown" ? 1 : -1)));
      render();
    } else if (e.key === "Enter" || e.key === "Tab") pick(at);
    else if (e.key === "Escape") close();
    else return;
    e.preventDefault();
    e.stopPropagation();
  };
  const off = (e: MouseEvent) => {
    if (!menu.contains(e.target as Node)) close();
  };
  render();
  document.body.append(menu);
  const host = hostEl().getBoundingClientRect();
  const c = cellRect(row, col);
  const mr = menu.getBoundingClientRect();
  const below = host.top + c.y + c.h + 1;
  menu.style.minWidth = `${Math.max(120, c.w + 18)}px`;
  menu.style.left = `${Math.max(4, Math.min(host.left + c.x, window.innerWidth - Math.max(mr.width, c.w + 18) - 8))}px`;
  menu.style.top = `${below + mr.height > window.innerHeight - 8 ? Math.max(8, host.top + c.y - mr.height - 1) : below}px`;
  document.addEventListener("keydown", onKey, true);
  setTimeout(() => {
    document.addEventListener("mousedown", off, true);
    if (menu.contains(search)) search.focus();
  }, 0);
}

let tip: HTMLElement;

/** Connects the lists and the hints to the grid. */
export function initValidation(host: HTMLElement) {
  gridHooks.listMenu = openList;
  tip = h("div", { class: "rule-tip" });
  host.append(tip);
  const prev = gridHooks.afterDraw;
  gridHooks.afterDraw = (v) => {
    prev(v);
    const { row, col } = S.sel.active;
    const rule = validationAt(S.wb.sheet, row, col);
    const on = !!(rule?.promptText || rule?.promptTitle);
    tip.classList.toggle("show", on);
    if (!on) return;
    tip.replaceChildren(...[rule!.promptTitle && h("strong", {}, rule!.promptTitle), rule!.promptText && h("div", {}, rule!.promptText)].filter((x): x is HTMLElement => !!x));
    const c = cellRect(row, col);
    const dd = listButtonRect();
    tip.style.left = `${c.x + c.w / 2 + (dd ? 12 : 0)}px`;
    tip.style.top = `${c.y + c.h + 6}px`;
  };
}

/**
 * Checks an entry against the cell's rule before it's kept. Returns true when it can be stored now. A refused
 * entry is explained; one that only needs a yes is stored by `keep` once the person agrees.
 */
export function checkEntry(row: number, col: number, cell: Cell, keep: () => void): "ok" | "refused" | "asking" {
  const sh = S.wb.sheet;
  const rule = validationAt(sh, row, col);
  if (!rule) return "ok";
  // Try the entry in place, since rules can look at the cell itself.
  const v = S.wb.tryCell(sh, row, col, cell, () => ({ ok: accepts(S.wb, sh, rule, row, col, S.wb.value(sh, row, col)) }));
  if (v.ok) return "ok";
  const title = rule.errorTitle || "That entry doesn't fit";
  const text = rule.errorText || `${addr(row, col)} needs ${describeValidation(rule)}.`;
  if (rule.strict === "information") {
    toast(text, 4000);
    return "ok";
  }
  if (rule.strict === "warning") {
    confirmBox(title, `${text} Keep it anyway?`, "Keep it").then((yes) => yes && keep());
    return "asking";
  }
  alertBox(title, text);
  return "refused";
}

const TYPES: [Validation["type"] | "any", string][] = [
  ["any", "Anything"], ["list", "A list to pick from"], ["whole", "Whole numbers"], ["decimal", "Any number"], ["date", "Dates"], ["time", "Times"], ["textLength", "Text of a certain length"], ["custom", "Entries that fit a formula"],
];
const OPS: [ValidationOp, string][] = [
  ["between", "between"], ["notBetween", "not between"], ["equal", "equal to"], ["notEqual", "not equal to"], ["greaterThan", "greater than"], ["lessThan", "less than"], ["greaterThanOrEqual", "at least"], ["lessThanOrEqual", "at most"],
];

export function validationDialog(preset?: Validation["type"]) {
  const sh = S.wb.sheet;
  const sel = ops.selectedRanges(false);
  const cur = validationAt(sh, S.sel.active.row, S.sel.active.col);
  const select = <T extends string>(items: [T, string][], value: T) => {
    const el = h("select", { class: "input" }, ...items.map(([v, l]) => h("option", { value: v }, l))) as HTMLSelectElement;
    el.value = value;
    return el;
  };
  const text = (value = "", placeholder = "") => h("input", { class: "input", value, placeholder, spellcheck: false }) as HTMLInputElement;
  const type = select(TYPES, preset ?? cur?.type ?? "list");
  const same = cur && cur.type === type.value ? cur : undefined;
  const list = h("textarea", { class: "input", rows: 4, placeholder: "One choice per line, or a range such as =Lists!A2:A20" }) as HTMLTextAreaElement;
  if (same?.type === "list") list.value = same.a.startsWith("=") ? same.a : same.a.split(",").map((t) => t.trim()).join("\n");
  const op = select(OPS, same?.op ?? "between");
  const a = text(same && same.type !== "list" ? same.a : "");
  const b = text(same?.b ?? "");
  const blank = h("input", { type: "checkbox", checked: cur?.allowBlank ?? true }) as HTMLInputElement;
  const strict = select([["stop", "Refuse it"], ["warning", "Ask first"], ["information", "Allow it, with a message"]], cur?.strict ?? "stop");
  const prompt = text(cur?.promptText, "Shown when the cell is selected (optional)");
  const message = text(cur?.errorText, "Shown when an entry doesn't fit (optional)");
  const listField = field("Choices", list);
  const limits = h("div", { class: "row gap" }, field("is", op), field("Value", a), field("and", b));
  const rest = h("div", {}, h("label", { class: "check" }, blank, " Allow the cell to be left empty"), field("Other entries", strict), field("Hint", prompt), field("Message", message));
  const update = () => {
    const t = type.value;
    listField.style.display = t === "list" ? "" : "none";
    limits.style.display = t === "any" || t === "list" ? "none" : "";
    (op.parentElement as HTMLElement).style.display = t === "custom" ? "none" : "";
    (b.parentElement as HTMLElement).style.display = t !== "custom" && /between/i.test(op.value) ? "" : "none";
    rest.style.display = t === "any" ? "none" : "";
    a.placeholder = t === "custom" ? `=LEN(${addr(sel[0].r1, sel[0].c1)})=8` : t === "date" ? "dd/mm/yyyy" : t === "time" ? "hh:mm" : "0";
  };
  type.addEventListener("change", update);
  op.addEventListener("change", update);
  update();
  openDialog("Data Validation", [
    h("p", {}, `What can be typed in ${sel.map(rangeAddr).join(", ")}:`),
    field("Allow", type), listField, limits, rest,
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], {
    width: 440,
    onButton: (choice) => {
      if (choice !== "ok") return;
      let rule: Validation | null = null;
      if (type.value !== "any") {
        const t = type.value as Validation["type"];
        let first = t === "list" ? list.value.trim() : a.value.trim();
        if (t === "list" && !first.startsWith("=")) {
          if (/^(?:'[^']+'|\w+)!\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?$/i.test(first) || /^\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+$/i.test(first)) first = "=" + first;
          else first = first.split("\n").map((x) => x.trim()).filter(Boolean).join(",");
        }
        if (t === "custom" && first && !first.startsWith("=")) first = "=" + first;
        const second = t !== "custom" && t !== "list" && /between/i.test(op.value) ? b.value.trim() : undefined;
        if (!first || second === "") {
          toast(t === "list" ? "Type the choices first." : "Fill in the value first.");
          return false;
        }
        for (const x of [first, second]) {
          if (!x?.startsWith("=")) continue;
          try {
            parseFormula(x.slice(1));
          } catch (e) {
            toast(e instanceof Error ? e.message : "That formula can't be read.");
            return false;
          }
        }
        // A fixed list stays put as the rule is applied down the sheet.
        if (t === "list" && first.startsWith("=")) first = first.replace(/(^=|!|:)\$?([A-Z]{1,3})\$?(\d+)(?=$|:)/gi, "$1$$$2$$$3");
        rule = { id: uid("dv"), range: sel.map(rangeAddr).join(" "), type: t, op: op.value as ValidationOp, a: first, b: second, allowBlank: blank.checked, strict: strict.value as Validation["strict"], promptText: prompt.value.trim() || undefined, errorText: message.value.trim() || undefined };
      }
      ops.tx("Data Validation", () => {
        // Rules that only covered these cells are replaced.
        const inside = (v: Validation) => ranges(v.range).every((r) => sel.some((s) => r.r1 >= s.r1 && r.r2 <= s.r2 && r.c1 >= s.c1 && r.c2 <= s.c2));
        const now = S.wb.sheet;
        now.validations = now.validations.filter((v) => !inside(v));
        if (rule) now.validations.push(rule);
        else if (sel.some((s) => validationAt(now, s.r1, s.c1))) now.validations.push(...carveOut(now.validations.splice(0), sel));
      });
    },
  });
}

/** Rules with some cells taken out of the areas they cover. */
function carveOut(rules: Validation[], holes: { r1: number; c1: number; r2: number; c2: number }[]): Validation[] {
  return rules.flatMap((v) => {
    let parts = ranges(v.range);
    for (const x of holes) {
      parts = parts.flatMap((r) => {
        if (x.r1 > r.r2 || x.r2 < r.r1 || x.c1 > r.c2 || x.c2 < r.c1) return [r];
        const top = Math.max(r.r1, x.r1), bottom = Math.min(r.r2, x.r2);
        return [
          { ...r, r2: x.r1 - 1 }, { ...r, r1: x.r2 + 1 },
          { r1: top, r2: bottom, c1: r.c1, c2: x.c1 - 1 }, { r1: top, r2: bottom, c1: x.c2 + 1, c2: r.c2 },
        ].filter((p) => p.r1 <= p.r2 && p.c1 <= p.c2);
      });
    }
    return parts.length ? [{ ...v, range: parts.map(rangeAddr).join(" ") }] : [];
  });
}

export const canOpenList = () => !isEditing() && validationAt(S.wb.sheet, S.sel.active.row, S.sel.active.col)?.type === "list";
