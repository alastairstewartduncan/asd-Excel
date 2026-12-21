// Goal Seek: finds the input that makes a formula reach a wanted result.
import { addr, parseAddr } from "../engine/address";
import type { Sheet, Workbook } from "../engine/workbook";
import * as ops from "../ops";
import { S } from "../state";
import { h, openDialog, toast } from "../ui/dom";

/** Finds x where fn(x) is the target, or the closest it got. fn gives null where there's no number. */
export function solve(fn: (x: number) => number | null, target: number, start: number): { x: number; found: boolean } {
  const gap = (x: number) => {
    const y = fn(x);
    return y === null || !isFinite(y) ? null : y - target;
  };
  const close = Math.max(1e-9, Math.abs(target) * 1e-10);
  let best = { x: start, err: Infinity };
  const look = (x: number) => {
    const g = gap(x);
    if (g !== null && Math.abs(g) < best.err) best = { x, err: Math.abs(g) };
    return g;
  };
  // Search outwards from the starting value, in both directions, for a change of sign.
  const g0 = look(start);
  let lo: { x: number; g: number } | null = null, hi: { x: number; g: number } | null = null;
  if (g0 !== null && Math.abs(g0) <= close) return { x: start, found: true };
  const ends = [-1, 1].map((dir) => ({ dir, x: start, g: g0 }));
  let step = Math.max(Math.abs(start) * 0.01, 0.01);
  for (let i = 0; i < 90 && !lo; i++, step *= 1.6) {
    for (const e of ends) {
      const x = e.x + e.dir * step;
      const g = look(x);
      if (g !== null && e.g !== null && Math.sign(g) !== Math.sign(e.g)) {
        lo = { x: e.x, g: e.g };
        hi = { x, g };
        break;
      }
      e.x = x;
      e.g = g;
    }
  }
  if (!lo || !hi) return { x: best.x, found: best.err <= close * 100 };
  for (let i = 0; i < 200 && best.err > close; i++) {
    // Straight-line guesses, with halving to be sure of getting there.
    const guess: number = i % 3 === 2 ? (lo.x + hi.x) / 2 : hi.x - (hi.g * (hi.x - lo.x)) / (hi.g - lo.g);
    const g: number | null = look(guess);
    if (g === null || guess === lo.x || guess === hi.x) {
      if (i % 3 === 2) break;
      continue;
    }
    if (Math.sign(g) === Math.sign(lo.g)) lo = { x: guess, g };
    else hi = { x: guess, g };
  }
  // A jump across the target (a step, or a division by zero) isn't an answer.
  return { x: best.x, found: best.err <= Math.max(1e-6, Math.abs(target) * 1e-7) };
}

/** Shortens an answer when the shorter number reaches the goal just as well. */
function tidy(fn: (x: number) => number | null, target: number, x: number): number {
  const miss = (n: number) => Math.abs((fn(n) ?? Infinity) - target);
  for (let d = 1; d < 12; d++) {
    const n = +x.toPrecision(d);
    if (miss(n) <= Math.max(1e-9, Math.abs(target) * 1e-10)) return n;
  }
  return x;
}

export function goalSeek(wb: Workbook, sh: Sheet, goal: { row: number; col: number }, target: number, input: { row: number; col: number }): { x: number; found: boolean } {
  const cell = wb.getCell(sh, input.row, input.col);
  const fn = (x: number) => wb.tryCell(sh, input.row, input.col, { ...cell, v: x, f: undefined }, () => {
    const v = wb.value(sh, goal.row, goal.col);
    return typeof v === "number" ? v : null;
  });
  const start = typeof cell?.v === "number" ? cell.v : 0;
  const r = solve(fn, target, start);
  return r.found ? { x: tidy(fn, target, r.x), found: true } : r;
}

export function goalSeekDialog() {
  const sh = S.wb.sheet;
  const a = S.sel.active;
  const field = (label: string, control: HTMLElement) => h("label", { class: "field" }, h("span", {}, label), control);
  const goal = h("input", { class: "input", value: S.wb.getCell(sh, a.row, a.col)?.f !== undefined ? addr(a.row, a.col) : "", placeholder: "a cell with a formula, e.g. B10" }) as HTMLInputElement;
  const target = h("input", { class: "input", placeholder: "e.g. 500" }) as HTMLInputElement;
  const input = h("input", { class: "input", placeholder: "the cell to change, e.g. B2" }) as HTMLInputElement;
  openDialog("Goal Seek", [h("p", {}, "Finds the value to type in one cell so that a formula gives the result you want."), field("Make this cell", goal), field("equal to", target), field("by changing", input)],
    [{ label: "Cancel", value: "cancel" }, { label: "Find it", value: "ok", primary: true }], {
      width: 380,
      onButton: (v) => {
        if (v !== "ok") return;
        const g = parseAddr(goal.value.trim().replace(/\$/g, "")), i = parseAddr(input.value.trim().replace(/\$/g, ""));
        const t = Number(target.value.replace(/[£$€, ]/g, "").replace(/^(.*)%$/, (_, n: string) => String(+n / 100)));
        const problem = !g || S.wb.getCell(sh, g.row, g.col)?.f === undefined ? "The first cell needs a formula in it." : !target.value.trim() || isNaN(t) ? "Type the number you want." : !i ? "Type the cell to change." : S.wb.getCell(sh, i.row, i.col)?.f !== undefined ? "The cell to change holds a formula. Pick one with a plain number." : "";
        if (problem) {
          toast(problem);
          return false;
        }
        const r = goalSeek(S.wb, sh, g!, t, i!);
        if (!r.found) {
          toast(`No value in ${addr(i!.row, i!.col)} gives that result.`, 4000);
          return false;
        }
        ops.tx("Goal Seek", () => S.wb.setContent(sh, i!.row, i!.col, r.x));
        toast(`${addr(i!.row, i!.col)} is now ${+r.x.toPrecision(10)}. Press Ctrl+Z to go back.`, 5000);
      },
    });
}
