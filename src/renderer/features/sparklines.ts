// Insert ▸ Sparklines: tiny charts in cells, one for each row (or column) of numbers.
import { addr, normRange, parseRange, rangeAddr, type Range } from "../engine/address";
import { uid, type Sparkline } from "../engine/workbook";
import * as ops from "../ops";
import { S, curRange } from "../state";
import { h, openDialog, toast } from "../ui/dom";

/** Pairs cells with the rows or columns of numbers they show. Null when the sizes don't match. */
export function pairUp(data: Range, cells: Range): { cell: string; range: string }[] | null {
  const n = (cells.r2 - cells.r1 + 1) * (cells.c2 - cells.c1 + 1);
  if (cells.r1 !== cells.r2 && cells.c1 !== cells.c2) return null;
  const at = (i: number) => (cells.c1 === cells.c2 ? addr(cells.r1 + i, cells.c1) : addr(cells.r1, cells.c1 + i));
  if (n === 1) return [{ cell: at(0), range: rangeAddr(data) }];
  const rows = data.r2 - data.r1 + 1, cols = data.c2 - data.c1 + 1;
  // A column of cells takes a row each, when both fit.
  const byRow = n === rows && (n !== cols || cells.c1 === cells.c2);
  if (!byRow && n !== cols) return null;
  return Array.from({ length: n }, (_, i) => ({ cell: at(i), range: rangeAddr(byRow ? { ...data, r1: data.r1 + i, r2: data.r1 + i } : { ...data, c1: data.c1 + i, c2: data.c1 + i }) }));
}

export function sparklineDialog(type: Sparkline["type"] = "line") {
  const sel = normRange(curRange());
  const sh = S.wb.sheet;
  // With numbers selected, the sparklines go in the next column; with empty cells selected, they go there.
  const filled = S.wb.hasContent(sh, sel.r1, sel.c1) && (sel.r1 !== sel.r2 || sel.c1 !== sel.c2);
  const data = h("input", { class: "input", value: filled ? rangeAddr(sel) : "", placeholder: "e.g. B2:M9" }) as HTMLInputElement;
  const cells = h("input", { class: "input", value: rangeAddr(filled ? { ...sel, c1: sel.c2 + 1, c2: sel.c2 + 1 } : sel) }) as HTMLInputElement;
  const kind = h("select", { class: "input" }, h("option", { value: "line" }, "Line"), h("option", { value: "column" }, "Column"), h("option", { value: "winloss" }, "Win/loss")) as HTMLSelectElement;
  kind.value = type;
  const color = h("input", { type: "color", value: "#107c41" }) as HTMLInputElement;
  const field = (label: string, control: HTMLElement) => h("label", { class: "field" }, h("span", {}, label), control);
  openDialog("Sparklines", [field("Numbers", data), field("Put them in", cells), h("div", { class: "row gap" }, field("Type", kind), field("Colour", color))],
    [{ label: "Cancel", value: "cancel" }, { label: "Insert", value: "ok", primary: true }], {
      width: 380,
      onButton: (v) => {
        if (v !== "ok") return;
        const from = parseRange(data.value.trim().replace(/\$/g, "")), to = parseRange(cells.value.trim().replace(/\$/g, ""));
        if (!from || !to) {
          toast("Type both ranges, such as B2:M9 and N2:N9.");
          return false;
        }
        const pairs = pairUp(normRange(from), normRange(to));
        if (!pairs) {
          toast("Pick one cell for each row or column of numbers.");
          return false;
        }
        ops.tx("Insert Sparklines", () => {
          const there = new Set(pairs.map((p) => p.cell));
          S.wb.sheet.sparklines = [...S.wb.sheet.sparklines.filter((s) => !there.has(s.cell)), ...pairs.map((p) => ({ id: uid("sp"), type: kind.value as Sparkline["type"], color: color.value, ...p }))];
        });
      },
    });
}

export function clearSparklines() {
  const picked = new Set<string>();
  ops.forEachSelected((r, c) => picked.add(addr(r, c)));
  ops.tx("Clear Sparklines", () => {
    S.wb.sheet.sparklines = S.wb.sheet.sparklines.filter((s) => !picked.has(s.cell));
  });
}
