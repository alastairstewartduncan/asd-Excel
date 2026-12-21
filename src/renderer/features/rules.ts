// Data validation: which entries a cell accepts, and the choices in its drop-down list.
import { inRange, parseRange } from "../engine/address";
import { formatValue, parseInput } from "../engine/format";
import { offsetFormula } from "../engine/parser";
import { CellError, Matrix, toBool, type Scalar, type Value } from "../engine/values";
import type { Sheet, Validation, ValidationOp, Workbook } from "../engine/workbook";

export const ranges = (text: string) => text.split(/[ ,]+/).map((t) => parseRange(t.replace(/\$/g, ""))).filter((r) => r !== null);

/** The rule for a cell. Later rules win. */
export function validationAt(sheet: Sheet, row: number, col: number): Validation | undefined {
  for (let i = sheet.validations.length - 1; i >= 0; i--) {
    const v = sheet.validations[i];
    if (ranges(v.range).some((r) => inRange(r, row, col))) return v;
  }
  return undefined;
}

/** A rule's formula as it applies to one of its cells (it's written for the first cell). */
function formulaFor(rule: Validation, text: string, row: number, col: number) {
  const first = ranges(rule.range)[0];
  return offsetFormula(text.slice(1), row - first.r1, col - first.c1);
}

function operand(wb: Workbook, sheet: Sheet, rule: Validation, text: string, row: number, col: number): Value {
  if (!text.startsWith("=")) return parseInput(text).value;
  const v = wb.evaluate(formulaFor(rule, text, row, col), sheet, row, col);
  return v instanceof Matrix ? v.get(0, 0) : v;
}

/** The choices in a list rule, as shown and as stored. */
export function listChoices(wb: Workbook, sheet: Sheet, rule: Validation, row: number, col: number): { text: string; value: Scalar }[] {
  if (rule.type !== "list") return [];
  if (!rule.a.startsWith("=")) return rule.a.split(",").map((t) => t.trim()).filter(Boolean).map((t) => ({ text: t, value: parseInput(t).value }));
  const v = wb.evaluate(formulaFor(rule, rule.a, row, col), sheet, row, col);
  const at = v instanceof Matrix ? v.origin : undefined;
  const src = at && wb.sheetByName(at.sheet);
  const cells = v instanceof Matrix ? v.rows.flatMap((line, i) => line.map((x, j) => ({ x, fmt: src ? wb.numFmt(src, at!.r + i, at!.c + j) : undefined }))) : [{ x: v, fmt: undefined }];
  const seen = new Set<string>();
  const out: { text: string; value: Scalar }[] = [];
  for (const { x, fmt } of cells) {
    if (x === null || x === "" || x instanceof CellError) continue;
    const text = formatValue(x, fmt).text;
    if (seen.has(text)) continue;
    seen.add(text);
    out.push({ text, value: x });
  }
  return out;
}

const OPS: Record<ValidationOp, (v: number, a: number, b: number) => boolean> = {
  between: (v, a, b) => v >= Math.min(a, b) && v <= Math.max(a, b),
  notBetween: (v, a, b) => v < Math.min(a, b) || v > Math.max(a, b),
  equal: (v, a) => v === a,
  notEqual: (v, a) => v !== a,
  greaterThan: (v, a) => v > a,
  lessThan: (v, a) => v < a,
  greaterThanOrEqual: (v, a) => v >= a,
  lessThanOrEqual: (v, a) => v <= a,
};

/** Whether a rule accepts a value in a cell. Custom formulas look at the sheet, so the value must be there already. */
export function accepts(wb: Workbook, sheet: Sheet, rule: Validation, row: number, col: number, v: Value): boolean {
  if (v === null || v === "") return rule.allowBlank;
  if (v instanceof CellError) return false;
  if (rule.type === "custom") {
    const r = operand(wb, sheet, rule, rule.a, row, col);
    return !(r instanceof CellError) && toBool(r) === true;
  }
  if (rule.type === "list") {
    const same = (x: Scalar) => (typeof x === "string" && typeof v === "string" ? (rule.a.startsWith("=") ? x.toLowerCase() === v.toLowerCase() : x === v) : x === v);
    return listChoices(wb, sheet, rule, row, col).some((c) => same(c.value) || c.text === String(v));
  }
  const n = rule.type === "textLength" ? String(v).length : v;
  if (typeof n !== "number" || (rule.type === "whole" && !Number.isInteger(n))) return false;
  const a = operand(wb, sheet, rule, rule.a, row, col);
  const b = operand(wb, sheet, rule, rule.b ?? "0", row, col);
  // A limit that isn't a number (an empty cell, say) can't be checked, so it doesn't get in the way.
  if (typeof a !== "number" || typeof b !== "number") return true;
  return OPS[rule.op](n, a, b);
}

const OP_WORDS: Record<ValidationOp, string> = {
  between: "between", notBetween: "not between", equal: "equal to", notEqual: "not equal to", greaterThan: "greater than", lessThan: "less than",
  greaterThanOrEqual: "greater than or equal to", lessThanOrEqual: "less than or equal to",
};
export const TYPE_WORDS: Record<Validation["type"], string> = {
  list: "a choice from the list", whole: "a whole number", decimal: "a number", date: "a date", time: "a time", textLength: "text with a length", custom: "an entry that fits a formula",
};

/** The rule in words, e.g. "a whole number between 1 and 10". */
export function describeValidation(v: Validation): string {
  if (v.type === "list") return v.a.startsWith("=") ? `a choice from ${v.a.slice(1)}` : `one of: ${v.a.split(",").map((t) => t.trim()).join(", ")}`;
  if (v.type === "custom") return `an entry where ${v.a.slice(1)} is true`;
  return `${TYPE_WORDS[v.type]} ${OP_WORDS[v.op]} ${v.a}${/between/i.test(v.op) ? ` and ${v.b}` : ""}`;
}
