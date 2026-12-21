// Evaluates a parsed formula against a workbook.
import { parseFormula, type Node, type RefInfo } from "./parser";
import { FUNCTIONS } from "./functions";
import { CellError, Matrix, err, isErr, scalar, toNumber, toText, compareValues, type Result, type Value } from "./values";

export interface EvalContext {
  /** Name of the sheet that holds the formula. */
  sheet: string;
  row: number;
  col: number;
  /** Value of one cell (formulas evaluated). */
  cell(sheet: string, row: number, col: number): Value;
  /** Values in a range, trimmed to the sheet's used area. Null when the sheet doesn't exist. */
  range(sheet: string, r1: number, c1: number, r2: number, c2: number): Matrix | null;
  /** A defined name: a reference or a formula. */
  name(name: string): RefInfo | string | null;
  sheetExists(name: string): boolean;
}

export interface Arg {
  node: Node;
  /** Evaluates the argument. Ranges come back as a Matrix. */
  value(): Result;
}

export type Fn = (args: Arg[], ctx: EvalContext) => Result;

export function evaluateFormula(formula: string, ctx: EvalContext): Result {
  let node: Node;
  try {
    node = parseFormula(formula);
  } catch {
    return err("#NAME?", "The formula has a syntax error.");
  }
  try {
    return evalNode(node, ctx);
  } catch (e) {
    if (e instanceof CellError) return e;
    if (e instanceof RangeError) return err("#NUM!");
    return err("#VALUE!", e instanceof Error ? e.message : String(e));
  }
}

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
    case "ref":
      return evalRef(node.ref, ctx);
    case "name": {
      const def = ctx.name(node.name);
      if (def === null) return err("#NAME?", `Unknown name "${node.name}"`);
      if (typeof def === "string") return evaluateFormula(def, ctx);
      return evalRef(def, ctx);
    }
    case "arr":
      return new Matrix(node.rows.map((r) => r.map((n) => scalar(evalNode(n, ctx)))));
    case "pct":
      return mapUnary(evalNode(node.a, ctx), (v) => {
        const n = toNumber(v);
        return isErr(n) ? n : n / 100;
      });
    case "un":
      return mapUnary(evalNode(node.a, ctx), (v) => {
        const n = toNumber(v);
        return isErr(n) ? n : -n;
      });
    case "bin":
      return binary(node.op, evalNode(node.a, ctx), evalNode(node.b, ctx));
    case "fn": {
      const fn = FUNCTIONS[node.name] ?? FUNCTIONS[node.name.replace(/^_XLFN\./, "").replace(/^_XLWS\./, "")];
      if (!fn) return err("#NAME?", `Unknown function ${node.name}`);
      const args: Arg[] = node.args.map((a) => ({ node: a, value: () => evalNode(a, ctx) }));
      return fn(args, ctx);
    }
  }
}

function evalRef(r: RefInfo, ctx: EvalContext): Result {
  const sheet = r.sheet ?? ctx.sheet;
  if (!ctx.sheetExists(sheet)) return err("#REF!");
  if (r.kind === "cell") return ctx.cell(sheet, r.r1, r.c1);
  const m = ctx.range(sheet, Math.min(r.r1, r.r2), Math.min(r.c1, r.c2), Math.max(r.r1, r.r2), Math.max(r.c1, r.c2));
  return m ?? err("#REF!");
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
