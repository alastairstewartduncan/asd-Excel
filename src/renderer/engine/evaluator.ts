// Evaluates a parsed formula against a workbook.
import { parseFormula, type Node, type RefInfo } from "./parser";
import { FUNCTIONS } from "./functions";
import { CellError, Lambda, Matrix, err, isErr, scalar, toNumber, toText, compareValues, type Result, type Value } from "./values";

export interface EvalContext {
  /** Name of the sheet that holds the formula. */
  sheet: string;
  row: number;
  col: number;
  /** Value of one cell (formulas evaluated). */
  cell(sheet: string, row: number, col: number): Value;
  /** Values in a range, trimmed to the sheet's used area. Null when the sheet doesn't exist. */
  range(sheet: string, r1: number, c1: number, r2: number, c2: number): Matrix | null;
  /** Everything that spills from a cell (its own value when nothing does). */
  spill(sheet: string, row: number, col: number): Result;
  /** A defined name: a reference or a formula. */
  name(name: string): RefInfo | string | null;
  sheetExists(name: string): boolean;
  /** The formula in a cell (without "="), if there is one. */
  formula(sheet: string, row: number, col: number): string | undefined;
  /** "filtered" or "hidden" when the row isn't showing. */
  rowState(sheet: string, row: number): "filtered" | "hidden" | null;
  sheetNames(): string[];
  /** A random number from 0 to 1 that stays the same until the workbook next recalculates. */
  random(): number;
  /** The date and time of this calculation. */
  now(): number;
  /** Ranges used as single values mean the cell on the formula's own row or column (older workbooks). */
  implicit?: boolean;
  /** Names given to values by LET and LAMBDA. */
  vars?: Map<string, Result>;
}

export interface Arg {
  node: Node;
  /** Evaluates the argument. Ranges come back as a Matrix. */
  value(): Result;
}

export type Fn = (args: Arg[], ctx: EvalContext) => Result;

/**
 * Thrown when formulas refer to formulas too deeply for the call stack (a long running balance, say).
 * The workbook catches it, works out the deep cell first and tries again.
 */
export class Defer {
  constructor(public sheetId: string, public row: number, public col: number) {}
}

/** True when an error is the JavaScript call stack running out rather than a mistake in a formula. */
export const isStackOverflow = (e: unknown) => e instanceof RangeError && /call stack|recursion/i.test(e.message);

export function evaluateFormula(formula: string, ctx: EvalContext): Result {
  let node: Node;
  try {
    node = parseFormula(formula);
  } catch (e) {
    if (isStackOverflow(e)) throw e;
    return err("#NAME?", "The formula has a syntax error.");
  }
  try {
    return evalNode(node, ctx);
  } catch (e) {
    if (e instanceof CellError) return e;
    if (e instanceof Defer || isStackOverflow(e)) throw e;
    if (e instanceof RangeError) return err("#NUM!");
    return err("#VALUE!", e instanceof Error ? e.message : String(e));
  }
}

/** An argument holding a value that has been worked out already. */
export const argOf = (v: Result): Arg => ({ node: { t: "val", v }, value: () => v });

export function evalNode(node: Node, ctx: EvalContext): Result {
  switch (node.t) {
    case "num":
      return node.v;
    case "str":
      return node.v;
    case "bool":
      return node.v;
    case "err":
      return err(node.v);
    case "empty":
      return null;
    case "val":
      return node.v;
    case "ref":
      return evalRef(node.ref, ctx);
    case "name": {
      const v = ctx.vars?.get(node.name.toUpperCase());
      if (v !== undefined) return v;
      const def = ctx.name(node.name);
      if (def === null) {
        // A function's name on its own is that function, as in BYROW(A1:C9, SUM).
        const fn = FUNCTIONS[node.name.toUpperCase()];
        if (fn) return new Lambda(1, (args) => fn(args.map(argOf), ctx), node.name.toUpperCase());
        return err("#NAME?", `Unknown name "${node.name}"`);
      }
      if (typeof def === "string") return evaluateFormula(def, { ...ctx, vars: undefined });
      return evalRef(def, ctx);
    }
    case "arr":
      return new Matrix(node.rows.map((r) => r.map((n) => scalar(evalNode(n, ctx)))));
    case "one":
      return intersect(evalNode(node.a, ctx), ctx);
    case "pct":
      return mapUnary(operand(node.a, ctx), (v) => {
        const n = toNumber(v);
        return isErr(n) ? n : n / 100;
      });
    case "un":
      return mapUnary(operand(node.a, ctx), (v) => {
        const n = toNumber(v);
        return isErr(n) ? n : -n;
      });
    case "bin":
      return binary(node.op, operand(node.a, ctx), operand(node.b, ctx));
    case "call":
      return callLambda(evalNode(node.fn, ctx), node.args.map((a) => evalNode(a, ctx)));
    case "fn": {
      const args = node.args.map((a) => makeArg(a, ctx));
      const local = ctx.vars?.get(node.name);
      if (local !== undefined) return callLambda(local, args.map((a) => a.value()));
      const fn = FUNCTIONS[node.name] ?? FUNCTIONS[node.name.replace(/^_XLFN\./, "").replace(/^_XLWS\./, "")];
      if (fn) return fn(args, ctx);
      // A name defined as a LAMBDA works as a function of the workbook.
      const def = ctx.name(node.name);
      if (typeof def === "string") return callLambda(evaluateFormula(def, { ...ctx, vars: undefined }), args.map((a) => a.value()));
      return err("#NAME?", `Unknown function ${node.name}`);
    }
  }
}

/** Arguments are worked out when first needed, and only once. */
function makeArg(node: Node, ctx: EvalContext): Arg {
  let done = false;
  let v: Result = null;
  return {
    node,
    value: () => {
      if (!done) {
        v = evalNode(node, ctx);
        done = true;
      }
      return v;
    },
  };
}

export function callLambda(f: Result, args: Result[]): Result {
  if (f instanceof Lambda) return f.call(args);
  return isErr(f) ? f : err("#VALUE!", "This isn't a function that can be called.");
}

/** A side of an operator. In older workbooks a plain range there means its cell on this row or column. */
function operand(node: Node, ctx: EvalContext): Result {
  const v = evalNode(node, ctx);
  return ctx.implicit && node.t === "ref" ? intersect(v, ctx) : v;
}

/** The value of a range on the formula's own row or column. */
export function intersect(v: Result, ctx: EvalContext): Value {
  if (!(v instanceof Matrix)) return v;
  if (!v.origin || (v.width === 1 && v.height === 1)) return scalar(v);
  const r = ctx.row - v.origin.r;
  const c = ctx.col - v.origin.c;
  if (v.width === 1) return r >= 0 && r < v.height ? v.get(r, 0) : err("#VALUE!", "The range has no cell on this row.");
  if (v.height === 1) return c >= 0 && c < v.width ? v.get(0, c) : err("#VALUE!", "The range has no cell in this column.");
  return err("#VALUE!");
}

function evalRef(r: RefInfo, ctx: EvalContext): Result {
  const sheet = r.sheet ?? ctx.sheet;
  if (!ctx.sheetExists(sheet)) return err("#REF!");
  if (r.spill) return ctx.spill(sheet, r.r1, r.c1);
  if (r.kind === "cell") return ctx.cell(sheet, r.r1, r.c1);
  const m = ctx.range(sheet, Math.min(r.r1, r.r2), Math.min(r.c1, r.c2), Math.max(r.r1, r.r2), Math.max(r.c1, r.c2));
  return m ?? err("#REF!");
}

/** The reference an argument stands for (a cell, a range, a name, OFFSET or INDIRECT), if it is one. */
export function refOf(a: Arg, ctx: EvalContext): RefInfo | null {
  if (a.node.t === "ref") {
    if (!a.node.ref.spill) return a.node.ref;
  } else if (a.node.t === "name" && !ctx.vars?.has(a.node.name.toUpperCase())) {
    const def = ctx.name(a.node.name);
    if (def && typeof def !== "string") return def;
  }
  const v = a.value();
  if (!(v instanceof Matrix) || !v.origin) return null;
  const { sheet, r, c } = v.origin;
  return { sheet, kind: "range", r1: r, c1: c, r2: r + v.height - 1, c2: c + v.width - 1, ar1: false, ac1: false, ar2: false, ac2: false };
}

// Functions that always give one value, whatever they're given.
const SINGLE = new Set([
  "SUM", "PRODUCT", "SUMPRODUCT", "SUBTOTAL", "AGGREGATE", "AVERAGE", "AVERAGEA", "MIN", "MAX", "MINIFS", "MAXIFS", "COUNT", "COUNTA", "COUNTBLANK",
  "MEDIAN", "MODE", "MODE.SNGL", "STDEV", "STDEV.S", "STDEVP", "STDEV.P", "VAR", "VAR.S", "VARP", "VAR.P", "CORREL", "SLOPE", "INTERCEPT",
  "AND", "OR", "XOR", "CONCAT", "TEXTJOIN", "ROWS", "COLUMNS", "NPV", "IRR", "GCD", "LCM", "TODAY", "NOW", "PI", "RAND", "NA", "TRUE", "FALSE", "TYPE",
]);

/** Whether a formula could give more than one value, so it may spill into the cells around it. */
export function canSpill(node: Node): boolean {
  switch (node.t) {
    case "ref":
      return node.ref.kind !== "cell" || !!node.ref.spill;
    case "name":
    case "arr":
    case "call":
      return true;
    case "val":
      return node.v instanceof Matrix;
    case "un":
    case "pct":
      return canSpill(node.a);
    case "bin":
      return canSpill(node.a) || canSpill(node.b);
    case "fn":
      if (SINGLE.has(node.name)) return false;
      if (ARRAY_FNS.has(node.name) || !FUNCTIONS[node.name]) return true;
      return node.args.some(canSpill);
    default:
      return false;
  }
}

/** Functions made to give several values. */
export const ARRAY_FNS = new Set([
  "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "RANDARRAY", "TRANSPOSE", "VSTACK", "HSTACK", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "TAKE", "DROP",
  "EXPAND", "CHOOSECOLS", "CHOOSEROWS", "TEXTSPLIT", "LET", "LAMBDA", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "GROUPBY", "PIVOTBY", "TRIMRANGE",
  "FREQUENCY", "MMULT", "MINVERSE", "MUNIT", "MODE.MULT", "TREND", "GROWTH", "LINEST", "OFFSET", "INDIRECT", "REGEXEXTRACT",
]);

/** Whether a formula uses one of the functions made to give several values. */
export function usesArrayFn(node: Node): boolean {
  switch (node.t) {
    case "fn":
      return ARRAY_FNS.has(node.name) || node.args.some(usesArrayFn);
    case "bin":
      return usesArrayFn(node.a) || usesArrayFn(node.b);
    case "un":
    case "pct":
    case "one":
      return usesArrayFn(node.a);
    case "call":
      return true;
    case "ref":
      return !!node.ref.spill;
    default:
      return false;
  }
}

function mapUnary(v: Result, fn: (v: Value) => Value): Result {
  if (v instanceof Matrix) return new Matrix(v.rows.map((row) => row.map(fn)));
  return fn(v);
}

/** Applies a binary operator, element by element when either side is an array. */
export function binary(op: string, a: Result, b: Result): Result {
  if (a instanceof Matrix || b instanceof Matrix) {
    const A = a instanceof Matrix ? a : Matrix.of(a);
    const B = b instanceof Matrix ? b : Matrix.of(b);
    const h = Math.max(A.height, B.height);
    const w = Math.max(A.width, B.width);
    const pick = (M: Matrix, r: number, c: number): Value => {
      const rr = M.height === 1 ? 0 : r;
      const cc = M.width === 1 ? 0 : c;
      if (rr >= M.height || cc >= M.width) return err("#N/A");
      return M.get(rr, cc);
    };
    const rows: Value[][] = [];
    for (let r = 0; r < h; r++) {
      const row: Value[] = [];
      for (let c = 0; c < w; c++) row.push(op1(op, pick(A, r, c), pick(B, r, c)));
      rows.push(row);
    }
    return new Matrix(rows);
  }
  return op1(op, a, b);
}

function op1(op: string, a: Value, b: Value): Value {
  if (isErr(a)) return a;
  if (isErr(b)) return b;
  switch (op) {
    case "&": {
      const x = toText(a);
      const y = toText(b);
      if (isErr(x)) return x;
      if (isErr(y)) return y;
      return x + y;
    }
    case "=":
    case "<>":
    case "<":
    case ">":
    case "<=":
    case ">=": {
      const c = compareValues(a, b);
      return op === "=" ? c === 0 : op === "<>" ? c !== 0 : op === "<" ? c < 0 : op === ">" ? c > 0 : op === "<=" ? c <= 0 : c >= 0;
    }
  }
  const x = toNumber(a);
  const y = toNumber(b);
  if (isErr(x)) return x;
  if (isErr(y)) return y;
  switch (op) {
    case "+":
      return x + y;
    case "-":
      return x - y;
    case "*":
      return x * y;
    case "/":
      return y === 0 ? err("#DIV/0!") : x / y;
    case "^": {
      if (x === 0 && y < 0) return err("#DIV/0!");
      const r = Math.pow(x, y);
      return isFinite(r) ? r : err("#NUM!");
    }
  }
  return err("#VALUE!");
}
