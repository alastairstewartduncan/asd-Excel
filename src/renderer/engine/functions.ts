// The worksheet function library.
import { refOf, type Arg, type EvalContext, type Fn } from "./evaluator";
import { colName } from "./address";
import { formatValue } from "./format";
import {
  CellError, Matrix, compareValues, dateToSerial, err, isErr, parseDateText, parseNumberText, parseTimeText,
  scalar, serialToParts, toBool, toNumber, toText, type Result, type Value,
} from "./values";

export const FUNCTIONS: Record<string, Fn> = {};

/** Categories for the Insert Function dialog and the Formulas tab. */
export const CATEGORIES: Record<string, string[]> = {};
/** One-line help for each function: syntax and description. */
export const HELP: Record<string, [string, string]> = {};

export function def(category: string, name: string, syntax: string, help: string, fn: Fn) {
  FUNCTIONS[name] = fn;
  (CATEGORIES[category] ??= []).push(name);
  HELP[name] = [syntax, help];
}

// ---------- argument helpers ----------

class Bail {
  constructor(public e: CellError) {}
}

/** Throws the error so the function returns it. */
export function chk<T>(v: T | CellError): T {
  if (v instanceof CellError) throw v;
  return v;
}

export const val = (a: Arg | undefined): Value => (a ? scalar(a.value()) : null);
export const num = (a: Arg | undefined, dflt?: number): number => {
  if (!a || a.node.t === "empty") {
    if (dflt === undefined && !a) throw err("#VALUE!");
    if (dflt !== undefined) return dflt;
  }
  return chk(toNumber(val(a)));
};
export const str = (a: Arg | undefined, dflt = ""): string => (!a || a.node.t === "empty" ? dflt : chk(toText(val(a))));
export const bool = (a: Arg | undefined, dflt = false): boolean => (!a || a.node.t === "empty" ? dflt : chk(toBool(val(a))));
export const int = (a: Arg | undefined, dflt?: number) => Math.trunc(num(a, dflt));

export function matrix(a: Arg): Matrix {
  const v = a.value();
  return v instanceof Matrix ? v : Matrix.of(v);
}

/** Numbers for SUM/AVERAGE/MIN/MAX: ranges skip text and booleans; direct arguments are converted. */
export function numbers(args: Arg[], opts: { countText?: boolean } = {}): number[] {
  const out: number[] = [];
  for (const a of args) {
    if (a.node.t === "empty") continue;
    const v = a.value();
    if (v instanceof Matrix) {
      for (const x of v.values()) {
        if (isErr(x)) throw x;
        if (typeof x === "number") out.push(x);
        else if (opts.countText && (typeof x === "string" || typeof x === "boolean")) out.push(typeof x === "boolean" ? Number(x) : 0);
      }
    } else {
      if (isErr(v)) throw v;
      if (v === null) continue;
      out.push(chk(toNumber(v)));
    }
  }
  return out;
}

export function flat(args: Arg[]): Value[] {
  const out: Value[] = [];
  for (const a of args) {
    const v = a.value();
    if (v instanceof Matrix) for (const x of v.values()) out.push(x);
    else out.push(v);
  }
  return out;
}

export function wrap(fn: Fn): Fn {
  return (args, ctx) => {
    try {
      return fn(args, ctx);
    } catch (e) {
      if (e instanceof CellError) return e;
      if (e instanceof Bail) return e.e;
      throw e;
    }
  };
}

export function math(category: string, name: string, syntax: string, help: string, fn: (...n: number[]) => number) {
  def(category, name, syntax, help, wrap((args) => {
    const r = fn(...args.map((a) => num(a)));
    return isFinite(r) ? r : err("#NUM!");
  }));
}

/** Applies fn to each element when an argument is a range (for use inside array formulas). */
function lift1(fn: (v: Value) => Value): Fn {
  return wrap((args) => {
    const v = args[0]?.value() ?? null;
    if (v instanceof Matrix) return new Matrix(v.rows.map((r) => r.map((x) => { try { return fn(x); } catch (e) { if (e instanceof CellError) return e; throw e; } })));
    return fn(v);
  });
}

// ---------- criteria (COUNTIF, SUMIF …) ----------

type Pred = (v: Value) => boolean;

export function wildcard(pattern: string): RegExp {
  let re = "";
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === "~" && i + 1 < pattern.length) re += pattern[++i].replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    else if (ch === "*") re += ".*";
    else if (ch === "?") re += ".";
    else re += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }
  return new RegExp(`^${re}$`, "i");
}

export function criteria(c: Value): Pred {
  if (typeof c === "number") return (v) => (typeof v === "number" ? v === c : typeof v === "string" && parseNumberText(v) === c);
  if (typeof c === "boolean") return (v) => v === c;
  if (c === null) return (v) => v === null || v === "";
  if (isErr(c)) return (v) => isErr(v) && v.code === c.code;
  const m = /^(<=|>=|<>|<|>|=)?(.*)$/s.exec(c)!;
  const op = m[1] ?? "=";
  const rhs = m[2];
  const n = rhs.trim() === "" ? null : parseNumberText(rhs);
  if (n !== null) {
    return (v) => {
      const x = typeof v === "number" ? v : null;
      if (x === null) return op === "<>";
      return op === "=" ? x === n : op === "<>" ? x !== n : op === "<" ? x < n : op === ">" ? x > n : op === "<=" ? x <= n : x >= n;
    };
  }
  const up = rhs.toUpperCase();
  if (up === "TRUE" || up === "FALSE") {
    const b = up === "TRUE";
    return (v) => (op === "<>" ? v !== b : v === b);
  }
  if (rhs === "") {
    if (op === "=") return (v) => v === null || v === "";
    if (op === "<>") return (v) => !(v === null || v === "");
  }
  if (op === "=" || op === "<>") {
    const re = /[*?~]/.test(rhs) ? wildcard(rhs) : null;
    const test = (v: Value) => {
      if (typeof v !== "string") return false;
      return re ? re.test(v) : v.toLowerCase() === rhs.toLowerCase();
    };
    return op === "=" ? test : (v) => !test(v);
  }
  return (v) => {
    if (typeof v !== "string") return false;
    const cmp = compareValues(v, rhs);
    return op === "<" ? cmp < 0 : op === ">" ? cmp > 0 : op === "<=" ? cmp <= 0 : cmp >= 0;
  };
}

function ifsCells(args: Arg[], start: number): boolean[] | CellError {
  // Pairs of (range, criterion) from args[start]; returns a mask over the first range.
  let mask: boolean[] | null = null;
  let shape: [number, number] | null = null;
  for (let i = start; i + 1 < args.length; i += 2) {
    const m = matrix(args[i]);
    if (shape && (m.height !== shape[0] || m.width !== shape[1])) return err("#VALUE!");
    shape = [m.height, m.width];
    const p = criteria(val(args[i + 1]));
    const vals = [...m.values()];
    mask = mask ? mask.map((ok, k) => ok && p(vals[k])) : vals.map(p);
  }
  return mask ?? [];
}

// ---------- math & statistics ----------

/** Smallest and largest without passing every number as an argument, which fails for long lists. */
const least = (xs: number[]) => xs.reduce((a, b) => (b < a ? b : a), Infinity);
const most = (xs: number[]) => xs.reduce((a, b) => (b > a ? b : a), -Infinity);
export const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);
export const mean = (xs: number[]) => (xs.length ? sum(xs) / xs.length : NaN);
export function variance(xs: number[], sample: boolean) {
  if (xs.length < (sample ? 2 : 1)) throw err("#DIV/0!");
  const m = mean(xs);
  return sum(xs.map((x) => (x - m) ** 2)) / (xs.length - (sample ? 1 : 0));
}
function median(xs: number[]) {
  if (!xs.length) throw err("#NUM!");
  const s = [...xs].sort((a, b) => a - b);
  const mid = s.length >> 1;
  return s.length % 2 ? s[mid] : (s[mid - 1] + s[mid]) / 2;
}
function roundTo(x: number, digits: number, mode: "round" | "up" | "down") {
  const f = 10 ** digits;
  const y = Math.abs(x) * f;
  // Correct for binary floating point (2.675 → 2.68 like Excel).
  const yy = +y.toPrecision(15);
  const r = mode === "round" ? Math.round(yy) : mode === "up" ? Math.ceil(yy) : Math.floor(yy);
  return (Math.sign(x) * r) / f;
}
function percentile(xs: number[], k: number, exclusive = false) {
  if (!xs.length || k < 0 || k > 1) throw err("#NUM!");
  const s = [...xs].sort((a, b) => a - b);
  const n = s.length;
  const pos = exclusive ? k * (n + 1) - 1 : k * (n - 1);
  if (pos < 0 || pos > n - 1) throw err("#NUM!");
  const lo = Math.floor(pos);
  const frac = pos - lo;
  return lo + 1 < n ? s[lo] + frac * (s[lo + 1] - s[lo]) : s[lo];
}

def("Math", "SUM", "SUM(number1, [number2], …)", "Adds numbers.", wrap((a) => sum(numbers(a))));
def("Math", "PRODUCT", "PRODUCT(number1, …)", "Multiplies numbers.", wrap((a) => numbers(a).reduce((x, y) => x * y, 1)));
def("Math", "SUMPRODUCT", "SUMPRODUCT(array1, [array2], …)", "Multiplies matching items in arrays and adds the results.", wrap((args) => {
  const ms = args.map(matrix);
  const h = ms[0].height, w = ms[0].width;
  if (ms.some((m) => m.height !== h || m.width !== w)) return err("#VALUE!");
  let total = 0;
  for (let r = 0; r < h; r++) for (let c = 0; c < w; c++) {
    let p = 1;
    for (const m of ms) {
      const v = m.get(r, c);
      if (isErr(v)) return v;
      p *= typeof v === "number" ? v : typeof v === "boolean" && ms.length === 1 ? 0 : 0;
    }
    total += p;
  }
  return total;
}));
def("Math", "SUMIF", "SUMIF(range, criteria, [sum_range])", "Adds the cells that meet a condition.", wrap((args) => {
  const range = matrix(args[0]);
  const p = criteria(val(args[1]));
  const sr = args[2] && args[2].node.t !== "empty" ? matrix(args[2]) : range;
  let total = 0;
  range.rows.forEach((row, r) => row.forEach((v, c) => {
    if (p(v)) {
      const x = sr.get(r, c);
      if (typeof x === "number") total += x;
    }
  }));
  return total;
}));
def("Math", "SUMIFS", "SUMIFS(sum_range, criteria_range1, criteria1, …)", "Adds the cells that meet several conditions.", wrap((args) => {
  const sr = [...matrix(args[0]).values()];
  const mask = chk(ifsCells(args, 1));
  if (mask.length !== sr.length) return err("#VALUE!");
  return sum(sr.filter((v, i) => mask[i] && typeof v === "number") as number[]);
}));
def("Math", "ABS", "ABS(number)", "Absolute value.", lift1((v) => Math.abs(chk(toNumber(v)))));
math("Math", "SQRT", "SQRT(number)", "Square root.", (x) => (x < 0 ? NaN : Math.sqrt(x)));
math("Math", "POWER", "POWER(number, power)", "A number raised to a power.", (x, y) => x ** y);
math("Math", "EXP", "EXP(number)", "e raised to a power.", Math.exp);
math("Math", "LN", "LN(number)", "Natural logarithm.", (x) => (x <= 0 ? NaN : Math.log(x)));
math("Math", "LOG10", "LOG10(number)", "Base-10 logarithm.", (x) => (x <= 0 ? NaN : Math.log10(x)));
def("Math", "LOG", "LOG(number, [base])", "Logarithm to a base (10 if left out).", wrap((a) => {
  const x = num(a[0]);
  const b = num(a[1], 10);
  if (x <= 0 || b <= 0 || b === 1) return err("#NUM!");
  return Math.log(x) / Math.log(b);
}));
def("Math", "MOD", "MOD(number, divisor)", "Remainder after division.", wrap((a) => {
  const x = num(a[0]);
  const d = num(a[1]);
  if (d === 0) return err("#DIV/0!");
  return x - d * Math.floor(x / d);
}));
def("Math", "INT", "INT(number)", "Rounds down to the nearest whole number.", lift1((v) => Math.floor(chk(toNumber(v)))));
def("Math", "TRUNC", "TRUNC(number, [digits])", "Cuts off the decimal part.", wrap((a) => roundTo(num(a[0]), int(a[1], 0), "down")));
def("Math", "ROUND", "ROUND(number, digits)", "Rounds to a number of digits.", wrap((a) => roundTo(num(a[0]), int(a[1], 0), "round")));
def("Math", "ROUNDUP", "ROUNDUP(number, digits)", "Rounds away from zero.", wrap((a) => roundTo(num(a[0]), int(a[1], 0), "up")));
def("Math", "ROUNDDOWN", "ROUNDDOWN(number, digits)", "Rounds towards zero.", wrap((a) => roundTo(num(a[0]), int(a[1], 0), "down")));
def("Math", "MROUND", "MROUND(number, multiple)", "Rounds to the nearest multiple.", wrap((a) => {
  const x = num(a[0]);
  const m = num(a[1]);
  if (m === 0) return 0;
  if (Math.sign(x) * Math.sign(m) < 0) return err("#NUM!");
  return Math.round(+(x / m).toPrecision(15)) * m;
}));
def("Math", "CEILING", "CEILING(number, [significance])", "Rounds up to a multiple.", wrap((a) => {
  const x = num(a[0]);
  const s = num(a[1], 1);
  return s === 0 ? 0 : Math.ceil(+(x / s).toPrecision(15)) * s;
}));
FUNCTIONS["CEILING.MATH"] = FUNCTIONS.CEILING;
def("Math", "FLOOR", "FLOOR(number, [significance])", "Rounds down to a multiple.", wrap((a) => {
  const x = num(a[0]);
  const s = num(a[1], 1);
  if (s === 0) return err("#DIV/0!");
  return Math.floor(+(x / s).toPrecision(15)) * s;
}));
FUNCTIONS["FLOOR.MATH"] = FUNCTIONS.FLOOR;
math("Math", "EVEN", "EVEN(number)", "Rounds up to an even integer.", (x) => Math.sign(x) * Math.ceil(Math.abs(x) / 2) * 2);
math("Math", "ODD", "ODD(number)", "Rounds up to an odd integer.", (x) => { const r = Math.ceil(Math.abs(x)); return Math.sign(x || 1) * (r % 2 ? r : r + 1); });
math("Math", "SIGN", "SIGN(number)", "1, 0 or -1 for the sign of a number.", Math.sign);
math("Math", "PI", "PI()", "The number π.", () => Math.PI);
def("Math", "RAND", "RAND()", "A random number between 0 and 1.", (_a, ctx) => ctx.random());
def("Math", "RANDBETWEEN", "RANDBETWEEN(bottom, top)", "A random whole number between two numbers.", wrap((args, ctx) => {
  const a = Math.ceil(num(args[0])), b = Math.floor(num(args[1]));
  return b < a ? err("#NUM!") : Math.floor(ctx.random() * (b - a + 1)) + a;
}));
math("Math", "FACT", "FACT(number)", "Factorial.", (x) => { if (x < 0) return NaN; let r = 1; for (let i = 2; i <= Math.floor(x); i++) r *= i; return r; });
math("Math", "COMBIN", "COMBIN(number, chosen)", "Number of combinations.", (n, k) => { n = Math.floor(n); k = Math.floor(k); if (k < 0 || n < k) return NaN; let r = 1; for (let i = 1; i <= k; i++) r = (r * (n - k + i)) / i; return Math.round(r); });
math("Math", "GCD", "GCD(number1, number2)", "Greatest common divisor.", (...xs) => xs.map(Math.floor).reduce((a, b) => { while (b) [a, b] = [b, a % b]; return a; }));
math("Math", "LCM", "LCM(number1, number2)", "Least common multiple.", (...xs) => xs.map(Math.floor).reduce((a, b) => { const g = (x: number, y: number): number => (y ? g(y, x % y) : x); return (a * b) / g(a, b); }));
math("Math", "QUOTIENT", "QUOTIENT(numerator, denominator)", "Whole-number part of a division.", (a, b) => (b === 0 ? NaN : Math.trunc(a / b)));
math("Math", "DEGREES", "DEGREES(angle)", "Radians to degrees.", (x) => (x * 180) / Math.PI);
math("Math", "RADIANS", "RADIANS(angle)", "Degrees to radians.", (x) => (x * Math.PI) / 180);
math("Math", "SIN", "SIN(number)", "Sine.", Math.sin);
math("Math", "COS", "COS(number)", "Cosine.", Math.cos);
math("Math", "TAN", "TAN(number)", "Tangent.", Math.tan);
math("Math", "ASIN", "ASIN(number)", "Arcsine.", Math.asin);
math("Math", "ACOS", "ACOS(number)", "Arccosine.", Math.acos);
math("Math", "ATAN", "ATAN(number)", "Arctangent.", Math.atan);
math("Math", "ATAN2", "ATAN2(x, y)", "Arctangent from x and y.", (x, y) => Math.atan2(y, x));
/** A range without its filtered-out rows (and hidden ones, if asked) and without other subtotals. */
function showing(a: Arg, ctx: EvalContext, skipHidden: boolean): Arg {
  const ref = refOf(a, ctx);
  const v = a.value();
  if (!ref) return a;
  const sheet = ref.sheet ?? ctx.sheet;
  const m = v instanceof Matrix ? v : Matrix.of(v);
  const rows = m.rows.map((row, r) => {
    const state = ctx.rowState(sheet, ref.r1 + r);
    if (state === "filtered" || (state === "hidden" && skipHidden)) return row.map(() => null);
    return row.map((x, c) => (x !== null && /^(SUBTOTAL|AGGREGATE)\(/i.test(ctx.formula(sheet, ref.r1 + r, ref.c1 + c) ?? "") ? null : x));
  });
  return { node: a.node, value: () => new Matrix(rows) };
}
def("Math", "SUBTOTAL", "SUBTOTAL(function_num, ref1, …)", "A subtotal (1 AVERAGE, 2 COUNT, 3 COUNTA, 4 MAX, 5 MIN, 9 SUM …).", wrap((a, ctx) => {
  const n = int(a[0]) % 100;
  const map: Record<number, string> = { 1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT", 7: "STDEV", 8: "STDEVP", 9: "SUM", 10: "VAR", 11: "VARP" };
  const f = map[n];
  if (!f) return err("#VALUE!");
  return FUNCTIONS[f](a.slice(1).map((x) => showing(x, ctx, int(a[0]) > 100)), ctx);
}));
def("Math", "AGGREGATE", "AGGREGATE(function_num, options, ref1, …)", "Like SUBTOTAL, ignoring errors.", wrap((a, ctx) => {
  const n = int(a[0]);
  const map: Record<number, string> = { 1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT", 7: "STDEV.S", 8: "STDEV.P", 9: "SUM", 10: "VAR.S", 11: "VAR.P", 12: "MEDIAN" };
  const f = map[n];
  if (!f) return err("#VALUE!");
  const clean = a.slice(2).map((x): Arg => ({ node: x.node, value: () => { const v = x.value(); return v instanceof Matrix ? new Matrix(v.rows.map((r) => r.map((y) => (isErr(y) ? null : y)))) : isErr(v) ? null : v; } }));
  return FUNCTIONS[f](clean, ctx);
}));

def("Statistical", "AVERAGE", "AVERAGE(number1, …)", "The mean of the numbers.", wrap((a) => { const xs = numbers(a); return xs.length ? mean(xs) : err("#DIV/0!"); }));
def("Statistical", "AVERAGEA", "AVERAGEA(value1, …)", "Mean, counting text as 0 and TRUE as 1.", wrap((a) => { const xs = numbers(a, { countText: true }); return xs.length ? mean(xs) : err("#DIV/0!"); }));
def("Statistical", "AVERAGEIF", "AVERAGEIF(range, criteria, [average_range])", "Mean of the cells that meet a condition.", wrap((args) => {
  const range = matrix(args[0]);
  const p = criteria(val(args[1]));
  const ar = args[2] && args[2].node.t !== "empty" ? matrix(args[2]) : range;
  const xs: number[] = [];
  range.rows.forEach((row, r) => row.forEach((v, c) => { if (p(v)) { const x = ar.get(r, c); if (typeof x === "number") xs.push(x); } }));
  return xs.length ? mean(xs) : err("#DIV/0!");
}));
def("Statistical", "AVERAGEIFS", "AVERAGEIFS(average_range, criteria_range1, criteria1, …)", "Mean of the cells that meet several conditions.", wrap((args) => {
  const ar = [...matrix(args[0]).values()];
  const mask = chk(ifsCells(args, 1));
  const xs = ar.filter((v, i) => mask[i] && typeof v === "number") as number[];
  return xs.length ? mean(xs) : err("#DIV/0!");
}));
def("Statistical", "MIN", "MIN(number1, …)", "The smallest number.", wrap((a) => { const xs = numbers(a); return xs.length ? least(xs) : 0; }));
def("Statistical", "MAX", "MAX(number1, …)", "The largest number.", wrap((a) => { const xs = numbers(a); return xs.length ? most(xs) : 0; }));
def("Statistical", "MINIFS", "MINIFS(min_range, criteria_range1, criteria1, …)", "Smallest value that meets conditions.", wrap((args) => {
  const r = [...matrix(args[0]).values()];
  const mask = chk(ifsCells(args, 1));
  const xs = r.filter((v, i) => mask[i] && typeof v === "number") as number[];
  return xs.length ? least(xs) : 0;
}));
def("Statistical", "MAXIFS", "MAXIFS(max_range, criteria_range1, criteria1, …)", "Largest value that meets conditions.", wrap((args) => {
  const r = [...matrix(args[0]).values()];
  const mask = chk(ifsCells(args, 1));
  const xs = r.filter((v, i) => mask[i] && typeof v === "number") as number[];
  return xs.length ? most(xs) : 0;
}));
def("Statistical", "COUNT", "COUNT(value1, …)", "Counts cells that contain numbers.", wrap((args) => {
  let n = 0;
  for (const a of args) {
    const v = a.value();
    if (v instanceof Matrix) { for (const x of v.values()) if (typeof x === "number") n++; }
    else if (typeof v === "number" || (typeof v === "string" && parseNumberText(v) !== null) || typeof v === "boolean") n++;
  }
  return n;
}));
def("Statistical", "COUNTA", "COUNTA(value1, …)", "Counts cells that are not empty.", wrap((args) => flat(args.filter((a) => a.node.t !== "empty")).filter((v) => v !== null).length));
def("Statistical", "COUNTBLANK", "COUNTBLANK(range)", "Counts empty cells.", wrap((args) => {
  const m = matrix(args[0]);
  return [...m.values()].filter((v) => v === null || v === "").length;
}));
def("Statistical", "COUNTIF", "COUNTIF(range, criteria)", "Counts cells that meet a condition.", wrap((args) => {
  const p = criteria(val(args[1]));
  return [...matrix(args[0]).values()].filter(p).length;
}));
def("Statistical", "COUNTIFS", "COUNTIFS(criteria_range1, criteria1, …)", "Counts cells that meet several conditions.", wrap((args) => chk(ifsCells(args, 0)).filter(Boolean).length));
def("Statistical", "MEDIAN", "MEDIAN(number1, …)", "The middle number.", wrap((a) => median(numbers(a))));
def("Statistical", "MODE", "MODE(number1, …)", "The most common number.", wrap((a) => {
  const xs = numbers(a);
  const counts = new Map<number, number>();
  let best = NaN, bestN = 1;
  for (const x of xs) {
    const n = (counts.get(x) ?? 0) + 1;
    counts.set(x, n);
    if (n > bestN) { bestN = n; best = x; }
  }
  return isNaN(best) ? err("#N/A") : best;
}));
FUNCTIONS["MODE.SNGL"] = FUNCTIONS.MODE;
def("Statistical", "STDEV", "STDEV(number1, …)", "Standard deviation of a sample.", wrap((a) => Math.sqrt(variance(numbers(a), true))));
def("Statistical", "STDEVP", "STDEVP(number1, …)", "Standard deviation of a population.", wrap((a) => Math.sqrt(variance(numbers(a), false))));
def("Statistical", "VAR", "VAR(number1, …)", "Variance of a sample.", wrap((a) => variance(numbers(a), true)));
def("Statistical", "VARP", "VARP(number1, …)", "Variance of a population.", wrap((a) => variance(numbers(a), false)));
FUNCTIONS["STDEV.S"] = FUNCTIONS.STDEV;
FUNCTIONS["STDEV.P"] = FUNCTIONS.STDEVP;
FUNCTIONS["VAR.S"] = FUNCTIONS.VAR;
FUNCTIONS["VAR.P"] = FUNCTIONS.VARP;
def("Statistical", "LARGE", "LARGE(array, k)", "The k-th largest value.", wrap((a) => {
  const xs = numbers([a[0]]).sort((x, y) => y - x);
  const k = int(a[1]);
  return k < 1 || k > xs.length ? err("#NUM!") : xs[k - 1];
}));
def("Statistical", "SMALL", "SMALL(array, k)", "The k-th smallest value.", wrap((a) => {
  const xs = numbers([a[0]]).sort((x, y) => x - y);
  const k = int(a[1]);
  return k < 1 || k > xs.length ? err("#NUM!") : xs[k - 1];
}));
def("Statistical", "RANK", "RANK(number, ref, [order])", "Rank of a number in a list (0 = descending).", wrap((a) => {
  const x = num(a[0]);
  const xs = numbers([a[1]]);
  const asc = bool(a[2]);
  if (!xs.includes(x)) return err("#N/A");
  return 1 + xs.filter((y) => (asc ? y < x : y > x)).length;
}));
FUNCTIONS["RANK.EQ"] = FUNCTIONS.RANK;
def("Statistical", "PERCENTILE", "PERCENTILE(array, k)", "The k-th percentile (0 to 1).", wrap((a) => percentile(numbers([a[0]]), num(a[1]))));
FUNCTIONS["PERCENTILE.INC"] = FUNCTIONS.PERCENTILE;
def("Statistical", "PERCENTILE.EXC", "PERCENTILE.EXC(array, k)", "The k-th percentile, exclusive.", wrap((a) => percentile(numbers([a[0]]), num(a[1]), true)));
def("Statistical", "QUARTILE", "QUARTILE(array, quart)", "A quartile (0 to 4).", wrap((a) => percentile(numbers([a[0]]), int(a[1]) / 4)));
FUNCTIONS["QUARTILE.INC"] = FUNCTIONS.QUARTILE;
def("Statistical", "CORREL", "CORREL(array1, array2)", "Correlation coefficient.", wrap((a) => {
  const [xs, ys] = pairs(a[0], a[1]);
  const mx = mean(xs), my = mean(ys);
  let sxy = 0, sxx = 0, syy = 0;
  xs.forEach((x, i) => { sxy += (x - mx) * (ys[i] - my); sxx += (x - mx) ** 2; syy += (ys[i] - my) ** 2; });
  return sxx && syy ? sxy / Math.sqrt(sxx * syy) : err("#DIV/0!");
}));
def("Statistical", "SLOPE", "SLOPE(known_ys, known_xs)", "Slope of the trend line.", wrap((a) => {
  const [ys, xs] = pairs(a[0], a[1]);
  const mx = mean(xs), my = mean(ys);
  let sxy = 0, sxx = 0;
  xs.forEach((x, i) => { sxy += (x - mx) * (ys[i] - my); sxx += (x - mx) ** 2; });
  return sxx ? sxy / sxx : err("#DIV/0!");
}));
def("Statistical", "INTERCEPT", "INTERCEPT(known_ys, known_xs)", "Where the trend line crosses the y axis.", wrap((a, ctx) => {
  const [ys, xs] = pairs(a[0], a[1]);
  const s = FUNCTIONS.SLOPE(a, ctx);
  if (isErr(s)) return s;
  return mean(ys) - (s as number) * mean(xs);
}));
def("Statistical", "FORECAST", "FORECAST(x, known_ys, known_xs)", "Predicts a value along a linear trend.", wrap((a, ctx) => {
  const x = num(a[0]);
  const s = FUNCTIONS.SLOPE([a[1], a[2]], ctx);
  const i = FUNCTIONS.INTERCEPT([a[1], a[2]], ctx);
  if (isErr(s)) return s;
  if (isErr(i)) return i;
  return (i as number) + (s as number) * x;
}));
FUNCTIONS["FORECAST.LINEAR"] = FUNCTIONS.FORECAST;

export function pairs(a: Arg, b: Arg): [number[], number[]] {
  const A = [...matrix(a).values()];
  const B = [...matrix(b).values()];
  if (A.length !== B.length) throw err("#N/A");
  const xs: number[] = [], ys: number[] = [];
  A.forEach((x, i) => {
    const y = B[i];
    if (typeof x === "number" && typeof y === "number") { xs.push(x); ys.push(y); }
  });
  if (xs.length < 2) throw err("#DIV/0!");
  return [xs, ys];
}

// ---------- logical ----------

def("Logical", "IF", "IF(test, value_if_true, [value_if_false])", "Returns one value if a condition is true and another if it's false.", (a) => {
  const t = a[0] ? a[0].value() : null;
  if (t instanceof Matrix) {
    const tv = a[1] ? a[1].value() : true;
    const fv = a[2] ? a[2].value() : false;
    return new Matrix(t.rows.map((row, r) => row.map((x, c) => {
      const b = toBool(x);
      if (isErr(b)) return b;
      const src = b ? tv : fv;
      return src instanceof Matrix ? src.get(Math.min(r, src.height - 1), Math.min(c, src.width - 1)) : src;
    })));
  }
  const b = toBool(t);
  if (isErr(b)) return b;
  if (b) return a[1] ? (a[1].node.t === "empty" ? 0 : a[1].value()) : true;
  return a[2] ? (a[2].node.t === "empty" ? 0 : a[2].value()) : false;
});
def("Logical", "IFS", "IFS(test1, value1, [test2, value2], …)", "Returns the value for the first true condition.", (a) => {
  for (let i = 0; i + 1 < a.length; i += 2) {
    const b = toBool(scalar(a[i].value()));
    if (isErr(b)) return b;
    if (b) return a[i + 1].value();
  }
  return err("#N/A");
});
def("Logical", "IFERROR", "IFERROR(value, value_if_error)", "Returns a fallback if the value is an error.", (a) => {
  const v = a[0].value();
  if (v instanceof Matrix) return new Matrix(v.rows.map((r) => r.map((x) => (isErr(x) ? scalar(a[1]?.value() ?? null) : x))));
  return isErr(v) ? (a[1] ? a[1].value() : null) : v;
});
def("Logical", "IFNA", "IFNA(value, value_if_na)", "Returns a fallback if the value is #N/A.", (a) => {
  const v = a[0].value();
  if (v instanceof Matrix) return new Matrix(v.rows.map((r) => r.map((x) => (isErr(x) && x.code === "#N/A" ? scalar(a[1]?.value() ?? null) : x))));
  return isErr(v) && v.code === "#N/A" ? (a[1] ? a[1].value() : null) : v;
});
function logicalArgs(args: Arg[]): boolean[] {
  const out: boolean[] = [];
  for (const v of flat(args)) {
    if (isErr(v)) throw v;
    if (v === null || typeof v === "string") continue;
    out.push(!!v);
  }
  if (!out.length) throw err("#VALUE!");
  return out;
}
def("Logical", "AND", "AND(logical1, …)", "TRUE if every argument is true.", wrap((a) => logicalArgs(a).every(Boolean)));
def("Logical", "OR", "OR(logical1, …)", "TRUE if any argument is true.", wrap((a) => logicalArgs(a).some(Boolean)));
def("Logical", "XOR", "XOR(logical1, …)", "TRUE if an odd number of arguments are true.", wrap((a) => logicalArgs(a).filter(Boolean).length % 2 === 1));
def("Logical", "NOT", "NOT(logical)", "Reverses TRUE and FALSE.", lift1((v) => !chk(toBool(v))));
def("Logical", "TRUE", "TRUE()", "The value TRUE.", () => true);
def("Logical", "FALSE", "FALSE()", "The value FALSE.", () => false);
def("Logical", "SWITCH", "SWITCH(expression, value1, result1, …, [default])", "Matches a value against a list.", (a) => {
  const x = scalar(a[0].value());
  if (isErr(x)) return x;
  let i = 1;
  for (; i + 1 < a.length; i += 2) if (compareValues(x, scalar(a[i].value())) === 0) return a[i + 1].value();
  return i < a.length ? a[i].value() : err("#N/A");
});

// ---------- text ----------

def("Text", "CONCAT", "CONCAT(text1, …)", "Joins text.", wrap((a) => flat(a).map((v) => chk(toText(v))).join("")));
def("Text", "CONCATENATE", "CONCATENATE(text1, …)", "Joins text.", wrap((a) => a.map((x) => str(x)).join("")));
def("Text", "TEXTJOIN", "TEXTJOIN(delimiter, ignore_empty, text1, …)", "Joins text with a delimiter.", wrap((a) => {
  const d = str(a[0]);
  const skip = bool(a[1]);
  return flat(a.slice(2)).map((v) => chk(toText(v))).filter((s) => !(skip && s === "")).join(d);
}));
def("Text", "LEN", "LEN(text)", "Number of characters.", lift1((v) => chk(toText(v)).length));
def("Text", "LEFT", "LEFT(text, [num_chars])", "Characters from the start.", wrap((a) => { const n = int(a[1], 1); return n < 0 ? err("#VALUE!") : str(a[0]).slice(0, n); }));
def("Text", "RIGHT", "RIGHT(text, [num_chars])", "Characters from the end.", wrap((a) => { const n = int(a[1], 1); const s = str(a[0]); return n < 0 ? err("#VALUE!") : n === 0 ? "" : s.slice(-n); }));
def("Text", "MID", "MID(text, start, num_chars)", "Characters from the middle.", wrap((a) => { const s = int(a[1]); const n = int(a[2]); return s < 1 || n < 0 ? err("#VALUE!") : str(a[0]).substr(s - 1, n); }));
def("Text", "UPPER", "UPPER(text)", "Converts to capitals.", lift1((v) => chk(toText(v)).toUpperCase()));
def("Text", "LOWER", "LOWER(text)", "Converts to lower case.", lift1((v) => chk(toText(v)).toLowerCase()));
def("Text", "PROPER", "PROPER(text)", "Capitalises each word.", lift1((v) => chk(toText(v)).toLowerCase().replace(/(^|[^\p{L}'])(\p{L})/gu, (_m, p: string, c: string) => p + c.toUpperCase())));
def("Text", "TRIM", "TRIM(text)", "Removes extra spaces.", lift1((v) => chk(toText(v)).replace(/ +/g, " ").trim()));
def("Text", "CLEAN", "CLEAN(text)", "Removes non-printing characters.", lift1((v) => chk(toText(v)).replace(/[\x00-\x1f]/g, "")));
def("Text", "SUBSTITUTE", "SUBSTITUTE(text, old_text, new_text, [instance])", "Replaces text.", wrap((a) => {
  const s = str(a[0]), o = str(a[1]), n = str(a[2]);
  if (!o) return s;
  if (a[3] && a[3].node.t !== "empty") {
    const k = int(a[3]);
    if (k < 1) return err("#VALUE!");
    let idx = -1;
    for (let i = 0; i < k; i++) { idx = s.indexOf(o, idx + 1); if (idx < 0) return s; }
    return s.slice(0, idx) + n + s.slice(idx + o.length);
  }
  return s.split(o).join(n);
}));
def("Text", "REPLACE", "REPLACE(old_text, start, num_chars, new_text)", "Replaces characters by position.", wrap((a) => { const s = str(a[0]); const st = int(a[1]); const n = int(a[2]); return s.slice(0, st - 1) + str(a[3]) + s.slice(st - 1 + n); }));
def("Text", "FIND", "FIND(find_text, within_text, [start])", "Position of text (case-sensitive).", wrap((a) => {
  const i = str(a[1]).indexOf(str(a[0]), int(a[2], 1) - 1);
  return i < 0 ? err("#VALUE!") : i + 1;
}));
def("Text", "SEARCH", "SEARCH(find_text, within_text, [start])", "Position of text (not case-sensitive, wildcards allowed).", wrap((a) => {
  const f = str(a[0]);
  const s = str(a[1]);
  const start = int(a[2], 1) - 1;
  const re = new RegExp(wildcard(f).source.slice(1, -1), "i");
  const m = re.exec(s.slice(start));
  return m ? start + m.index + 1 : err("#VALUE!");
}));
def("Text", "REPT", "REPT(text, times)", "Repeats text.", wrap((a) => { const n = int(a[1]); return n < 0 ? err("#VALUE!") : str(a[0]).repeat(n); }));
def("Text", "EXACT", "EXACT(text1, text2)", "TRUE if two texts are exactly the same.", wrap((a) => str(a[0]) === str(a[1])));
def("Text", "CHAR", "CHAR(number)", "The character for a code.", wrap((a) => String.fromCharCode(int(a[0]))));
def("Text", "CODE", "CODE(text)", "The code of the first character.", wrap((a) => { const s = str(a[0]); return s ? s.charCodeAt(0) : err("#VALUE!"); }));
def("Text", "UNICHAR", "UNICHAR(number)", "The Unicode character for a number.", wrap((a) => String.fromCodePoint(int(a[0]))));
def("Text", "T", "T(value)", "The text, or empty if not text.", wrap((a) => { const v = val(a[0]); return typeof v === "string" ? v : ""; }));
def("Text", "N", "N(value)", "The number, or 0 if not a number.", wrap((a) => { const v = val(a[0]); return typeof v === "number" ? v : typeof v === "boolean" ? Number(v) : 0; }));
def("Text", "VALUE", "VALUE(text)", "Converts text to a number.", lift1((v) => { if (typeof v === "number") return v; const n = parseNumberText(chk(toText(v))); return n === null ? err("#VALUE!") : n; }));
def("Text", "NUMBERVALUE", "NUMBERVALUE(text, [decimal_sep], [group_sep])", "Converts text to a number with given separators.", wrap((a) => {
  let s = str(a[0]);
  const dec = str(a[1], "."), grp = str(a[2], ",");
  s = s.split(grp).join("").split(dec).join(".");
  const n = parseNumberText(s);
  return n === null ? err("#VALUE!") : n;
}));
def("Text", "TEXT", "TEXT(value, format_text)", "Formats a number as text.", wrap((a) => {
  const v = val(a[0]);
  if (isErr(v)) return v;
  const fmt = str(a[1]);
  const x = typeof v === "string" ? parseNumberText(v) ?? v : v;
  return formatValue(x, fmt).text;
}));
def("Text", "FIXED", "FIXED(number, [decimals], [no_commas])", "Formats a number with decimals.", wrap((a) => {
  const d = int(a[1], 2);
  const x = roundTo(num(a[0]), d, "round");
  return x.toLocaleString("en-GB", { minimumFractionDigits: Math.max(0, d), maximumFractionDigits: Math.max(0, d), useGrouping: !bool(a[2]) });
}));
def("Text", "DOLLAR", "DOLLAR(number, [decimals])", "Formats a number as currency.", wrap((a) => {
  const d = int(a[1], 2);
  return formatValue(roundTo(num(a[0]), d, "round"), `£#,##0${d > 0 ? "." + "0".repeat(d) : ""};-£#,##0${d > 0 ? "." + "0".repeat(d) : ""}`).text;
}));
def("Text", "TEXTBEFORE", "TEXTBEFORE(text, delimiter, [instance])", "Text before a delimiter.", wrap((a) => {
  const s = str(a[0]), d = str(a[1]); const k = int(a[2], 1);
  const parts = s.split(d);
  if (parts.length <= Math.abs(k)) return err("#N/A");
  return k > 0 ? parts.slice(0, k).join(d) : parts.slice(0, parts.length + k).join(d);
}));
def("Text", "TEXTAFTER", "TEXTAFTER(text, delimiter, [instance])", "Text after a delimiter.", wrap((a) => {
  const s = str(a[0]), d = str(a[1]); const k = int(a[2], 1);
  const parts = s.split(d);
  if (parts.length <= Math.abs(k)) return err("#N/A");
  return k > 0 ? parts.slice(k).join(d) : parts.slice(parts.length + k).join(d);
}));

// ---------- date & time ----------

export const dateArg = (a: Arg | undefined): number => {
  const v = val(a);
  if (typeof v === "string") {
    const d = parseDateText(v);
    if (d === null) throw err("#VALUE!");
    return d;
  }
  const n = chk(toNumber(v));
  if (n < 0) throw err("#NUM!");
  return n;
};

def("Date & Time", "TODAY", "TODAY()", "Today's date.", (_a, ctx) => Math.floor(ctx.now()));
def("Date & Time", "NOW", "NOW()", "The current date and time.", (_a, ctx) => ctx.now());
def("Date & Time", "DATE", "DATE(year, month, day)", "A date from year, month and day.", wrap((a) => {
  let y = int(a[0]);
  if (y < 1900) y += 1900;
  const s = dateToSerial(y, int(a[1]), int(a[2]));
  return s < 0 ? err("#NUM!") : s;
}));
def("Date & Time", "TIME", "TIME(hour, minute, second)", "A time of day.", wrap((a) => {
  const t = (int(a[0]) * 3600 + int(a[1]) * 60 + int(a[2])) / 86400;
  return t < 0 ? err("#NUM!") : t % 1;
}));
def("Date & Time", "YEAR", "YEAR(date)", "The year of a date.", wrap((a) => serialToParts(dateArg(a[0])).y));
def("Date & Time", "MONTH", "MONTH(date)", "The month of a date (1–12).", wrap((a) => serialToParts(dateArg(a[0])).m));
def("Date & Time", "DAY", "DAY(date)", "The day of the month.", wrap((a) => serialToParts(dateArg(a[0])).d));
def("Date & Time", "HOUR", "HOUR(time)", "The hour (0–23).", wrap((a) => serialToParts(dateArg(a[0])).h));
def("Date & Time", "MINUTE", "MINUTE(time)", "The minute.", wrap((a) => serialToParts(dateArg(a[0])).min));
def("Date & Time", "SECOND", "SECOND(time)", "The second.", wrap((a) => serialToParts(dateArg(a[0])).s));
def("Date & Time", "WEEKDAY", "WEEKDAY(date, [type])", "Day of the week (1 = Sunday by default; type 2 makes Monday 1).", wrap((a) => {
  const dow = serialToParts(dateArg(a[0])).dow;
  const t = int(a[1], 1);
  if (t === 1 || t === 17) return dow + 1;
  if (t === 2 || t === 11) return ((dow + 6) % 7) + 1;
  if (t === 3) return (dow + 6) % 7;
  if (t >= 12 && t <= 16) return ((dow - (t - 10) + 7) % 7) + 1;
  return err("#NUM!");
}));
def("Date & Time", "WEEKNUM", "WEEKNUM(date, [type])", "Week number of the year.", wrap((a) => {
  const d = dateArg(a[0]);
  const p = serialToParts(d);
  const jan1 = dateToSerial(p.y, 1, 1);
  const startDow = int(a[1], 1) === 2 ? 1 : 0;
  const jan1Dow = (serialToParts(jan1).dow - startDow + 7) % 7;
  return Math.floor((Math.floor(d) - jan1 + jan1Dow) / 7) + 1;
}));
def("Date & Time", "ISOWEEKNUM", "ISOWEEKNUM(date)", "ISO week number.", wrap((a) => {
  const d = Math.floor(dateArg(a[0]));
  const dow = (serialToParts(d).dow + 6) % 7; // Monday = 0
  const thursday = d - dow + 3;
  const y = serialToParts(thursday).y;
  return Math.floor((thursday - dateToSerial(y, 1, 1)) / 7) + 1;
}));
def("Date & Time", "EDATE", "EDATE(start_date, months)", "The same day a number of months later.", wrap((a) => {
  const p = serialToParts(dateArg(a[0]));
  const m = p.m + int(a[1]);
  const last = serialToParts(dateToSerial(p.y, m + 1, 0)).d;
  return dateToSerial(p.y, m, Math.min(p.d, last));
}));
def("Date & Time", "EOMONTH", "EOMONTH(start_date, months)", "The last day of a month.", wrap((a) => {
  const p = serialToParts(dateArg(a[0]));
  return dateToSerial(p.y, p.m + int(a[1]) + 1, 0);
}));
def("Date & Time", "DAYS", "DAYS(end_date, start_date)", "Days between two dates.", wrap((a) => Math.floor(dateArg(a[0])) - Math.floor(dateArg(a[1]))));
def("Date & Time", "DATEDIF", "DATEDIF(start, end, unit)", "Difference in \"Y\", \"M\", \"D\", \"YM\", \"MD\" or \"YD\".", wrap((a) => {
  const s = dateArg(a[0]), e = dateArg(a[1]);
  if (e < s) return err("#NUM!");
  const ps = serialToParts(s), pe = serialToParts(e);
  const unit = str(a[2]).toUpperCase();
  let months = (pe.y - ps.y) * 12 + (pe.m - ps.m);
  if (pe.d < ps.d) months--;
  switch (unit) {
    case "Y": return Math.floor(months / 12);
    case "M": return months;
    case "D": return Math.floor(e) - Math.floor(s);
    case "YM": return months % 12;
    case "MD": return pe.d >= ps.d ? pe.d - ps.d : Math.floor(e) - dateToSerial(pe.y, pe.m - 1, ps.d);
    case "YD": {
      let start = dateToSerial(pe.y, ps.m, ps.d);
      if (start > e) start = dateToSerial(pe.y - 1, ps.m, ps.d);
      return Math.floor(e) - start;
    }
  }
  return err("#NUM!");
}));
export function holidays(a: Arg | undefined): Set<number> {
  if (!a) return new Set();
  return new Set(flat([a]).filter((v) => typeof v === "number").map((v) => Math.floor(v as number)));
}
const isWorkday = (d: number, hol: Set<number>) => { const w = serialToParts(d).dow; return w !== 0 && w !== 6 && !hol.has(d); };
def("Date & Time", "NETWORKDAYS", "NETWORKDAYS(start, end, [holidays])", "Working days between two dates.", wrap((a) => {
  let s = Math.floor(dateArg(a[0])), e = Math.floor(dateArg(a[1]));
  const sign = e < s ? -1 : 1;
  if (e < s) [s, e] = [e, s];
  const hol = holidays(a[2]);
  let n = 0;
  for (let d = s; d <= e; d++) if (isWorkday(d, hol)) n++;
  return n * sign;
}));
def("Date & Time", "WORKDAY", "WORKDAY(start, days, [holidays])", "The date a number of working days away.", wrap((a) => {
  let d = Math.floor(dateArg(a[0]));
  let n = int(a[1]);
  const hol = holidays(a[2]);
  const step = n < 0 ? -1 : 1;
  while (n !== 0) {
    d += step;
    if (isWorkday(d, hol)) n -= step;
  }
  return d;
}));
def("Date & Time", "DATEVALUE", "DATEVALUE(date_text)", "Converts date text to a date.", wrap((a) => { const d = parseDateText(str(a[0])); return d === null ? err("#VALUE!") : Math.floor(d); }));
def("Date & Time", "TIMEVALUE", "TIMEVALUE(time_text)", "Converts time text to a time.", wrap((a) => {
  const s = str(a[0]);
  const t = parseTimeText(s) ?? parseDateText(s);
  return t === null ? err("#VALUE!") : t % 1;
}));
def("Date & Time", "YEARFRAC", "YEARFRAC(start, end, [basis])", "Fraction of a year between two dates.", wrap((a) => {
  let s = dateArg(a[0]), e = dateArg(a[1]);
  if (e < s) [s, e] = [e, s];
  const basis = int(a[2], 0);
  const ps = serialToParts(s), pe = serialToParts(e);
  if (basis === 0 || basis === 4) {
    let d1 = ps.d, d2 = pe.d;
    if (d1 === 31) d1 = 30;
    if (d2 === 31 && d1 >= 30) d2 = 30;
    return ((pe.y - ps.y) * 360 + (pe.m - ps.m) * 30 + (d2 - d1)) / 360;
  }
  const days = e - s;
  return basis === 2 ? days / 360 : basis === 3 ? days / 365 : days / 365.25;
}));

// ---------- lookup & reference ----------

/** The first column (or the only row) of a table, kept with the table so repeated lookups share it. */
const firstLists = new WeakMap<Matrix, Value[]>();
export function listOf(m: Matrix, vertical: boolean): Value[] {
  if (!vertical) return m.rows[0] ?? [];
  let l = firstLists.get(m);
  if (!l) firstLists.set(m, (l = m.rows.map((r) => r[0])));
  return l;
}

/** Positions of values in a list, built the second time a long list is searched so many lookups stay quick. */
const listIndex = new WeakMap<Value[], Map<string, number> | true>();
const indexKey = (v: Value) => (typeof v === "number" ? `n${+v.toPrecision(15)}` : typeof v === "string" ? `s${v.toLowerCase()}` : typeof v === "boolean" ? `b${v}` : null);
export function findExact(needle: Value, list: Value[]): number {
  const k = indexKey(needle);
  if (k === null) return -1;
  let ix = listIndex.get(list);
  if (!ix && list.length > 64) listIndex.set(list, true);
  if (ix === true) {
    ix = new Map();
    for (let i = 0; i < list.length; i++) {
      const vk = indexKey(list[i]);
      if (vk !== null && !ix.has(vk)) ix.set(vk, i);
    }
    listIndex.set(list, ix);
  }
  if (ix) return ix.get(k) ?? -1;
  return list.findIndex((v) => v !== null && typeof v === typeof needle && compareValues(v, needle) === 0);
}

function lookupIndex(needle: Value, list: Value[], mode: 0 | 1 | -1, wildcards = true): number {
  if (mode === 0) {
    if (typeof needle === "string" && wildcards && /[*?~]/.test(needle)) {
      const re = wildcard(needle);
      return list.findIndex((v) => typeof v === "string" && re.test(v));
    }
    return findExact(needle, list);
  }
  // Approximate match on sorted data (binary search like Excel).
  let lo = 0, hi = list.length - 1, best = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const v = list[mid];
    const c = v === null ? (mode === 1 ? -1 : 1) : compareValues(v, needle);
    if (mode === 1 ? c <= 0 : c >= 0) { best = mid; if (c === 0) { lo = mid + 1; if (mode === -1) break; } else lo = mid + 1; }
    else hi = mid - 1;
  }
  if (mode === 1) {
    // Prefer the last exact match.
    while (best + 1 < list.length && list[best + 1] !== null && compareValues(list[best + 1], needle) === 0) best++;
  }
  return best;
}

def("Lookup", "VLOOKUP", "VLOOKUP(lookup_value, table, col_index, [approximate])", "Looks up a value in the first column of a table and returns a value from another column.", wrap((a) => {
  const needle = val(a[0]);
  if (isErr(needle)) return needle;
  const t = matrix(a[1]);
  const ci = int(a[2]);
  if (ci < 1) return err("#VALUE!");
  if (ci > t.width) return err("#REF!");
  const approx = a[3] && a[3].node.t !== "empty" ? bool(a[3]) : true;
  const idx = lookupIndex(needle, listOf(t, true), approx ? 1 : 0);
  return idx < 0 ? err("#N/A") : t.get(idx, ci - 1);
}));
def("Lookup", "HLOOKUP", "HLOOKUP(lookup_value, table, row_index, [approximate])", "Looks up a value in the top row of a table.", wrap((a) => {
  const needle = val(a[0]);
  if (isErr(needle)) return needle;
  const t = matrix(a[1]);
  const ri = int(a[2]);
  if (ri < 1) return err("#VALUE!");
  if (ri > t.height) return err("#REF!");
  const approx = a[3] && a[3].node.t !== "empty" ? bool(a[3]) : true;
  const idx = lookupIndex(needle, t.rows[0] ?? [], approx ? 1 : 0);
  return idx < 0 ? err("#N/A") : t.get(ri - 1, idx);
}));
def("Lookup", "XLOOKUP", "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])", "Finds a value and returns the matching item from another range.", wrap((a) => {
  const needle = val(a[0]);
  if (isErr(needle)) return needle;
  const la = matrix(a[1]);
  const ra = matrix(a[2]);
  const vertical = la.width === 1;
  const list = listOf(la, vertical);
  const mode = int(a[4], 0);
  const search = int(a[5], 1);
  let idx = -1;
  const quick = mode === 0 && search > 0;
  const order = quick ? [] : list.map((_, i) => i);
  if (search < 0) order.reverse();
  if (quick) idx = findExact(needle, list);
  else
  if (mode === 0 || mode === 2) {
    const re = mode === 2 && typeof needle === "string" ? wildcard(needle) : null;
    idx = order.find((i) => (re ? typeof list[i] === "string" && re.test(list[i] as string) : list[i] !== null && compareValues(list[i], needle) === 0)) ?? -1;
  } else {
    // -1: exact or next smaller; 1: exact or next larger
    let bestVal: Value = null;
    for (const i of order) {
      const v = list[i];
      if (v === null || typeof v !== typeof needle) continue;
      const c = compareValues(v, needle);
      if (c === 0) { idx = i; break; }
      if ((mode === -1 && c < 0 && (idx < 0 || compareValues(v, bestVal) > 0)) || (mode === 1 && c > 0 && (idx < 0 || compareValues(v, bestVal) < 0))) { idx = i; bestVal = v; }
    }
  }
  if (idx < 0) return a[3] && a[3].node.t !== "empty" ? a[3].value() : err("#N/A");
  if (vertical) return ra.width === 1 ? ra.get(idx, 0) : new Matrix([ra.rows[idx] ?? []]);
  return ra.height === 1 ? ra.get(0, idx) : new Matrix(ra.rows.map((r) => [r[idx]]));
}));
def("Lookup", "MATCH", "MATCH(lookup_value, lookup_array, [match_type])", "Position of a value in a list (0 = exact).", wrap((a) => {
  const needle = val(a[0]);
  if (isErr(needle)) return needle;
  const m = matrix(a[1]);
  const list = listOf(m, m.width === 1);
  const t = int(a[2], 1);
  const idx = lookupIndex(needle, list, t === 0 ? 0 : t > 0 ? 1 : -1);
  return idx < 0 ? err("#N/A") : idx + 1;
}));
def("Lookup", "XMATCH", "XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])", "Position of a value in a list.", wrap((a) => {
  const needle = val(a[0]);
  const m = matrix(a[1]);
  const list = m.width === 1 ? m.rows.map((r) => r[0]) : m.rows[0];
  const mode = int(a[2], 0);
  let idx: number;
  if (mode === 0 || mode === 2) {
    const ix = list.map((_, i) => i);
    if (int(a[3], 1) < 0) ix.reverse();
    const re = mode === 2 && typeof needle === "string" ? wildcard(needle) : null;
    idx = ix.find((i) => (re ? typeof list[i] === "string" && re.test(list[i] as string) : list[i] !== null && compareValues(list[i], needle) === 0)) ?? -1;
  } else {
    const sorted = list.map((v, i) => ({ v, i })).filter((x) => x.v !== null && typeof x.v === typeof needle);
    const cands = sorted.filter((x) => (mode === -1 ? compareValues(x.v, needle) <= 0 : compareValues(x.v, needle) >= 0));
    cands.sort((p, q) => (mode === -1 ? compareValues(q.v, p.v) : compareValues(p.v, q.v)));
    idx = cands[0]?.i ?? -1;
  }
  return idx < 0 ? err("#N/A") : idx + 1;
}));
def("Lookup", "INDEX", "INDEX(array, row_num, [column_num])", "The value at a row and column of a range.", wrap((a) => {
  const m = matrix(a[0]);
  let r = int(a[1], 0);
  let c = int(a[2], 0);
  if (m.height === 1 && a.length === 2) { c = r; r = 1; }
  if (r < 0 || c < 0 || r > m.height || c > m.width) return err("#REF!");
  const from = m.origin;
  if (r === 0 && c === 0) return m;
  if (r === 0) return new Matrix(m.rows.map((row) => [row[c - 1]]), from && { ...from, c: from.c + c - 1 });
  if (c === 0) return m.width === 1 ? m.get(r - 1, 0) : new Matrix([m.rows[r - 1]], from && { ...from, r: from.r + r - 1 });
  return m.get(r - 1, c - 1);
}));
def("Lookup", "CHOOSE", "CHOOSE(index, value1, value2, …)", "Picks a value from a list by position.", wrap((a) => {
  const i = int(a[0]);
  if (i < 1 || i >= a.length) return err("#VALUE!");
  return a[i].value();
}));
/** ROW and COLUMN: one number for a cell, or a list of them for a range. */
function position(a: Arg[], ctx: EvalContext, axis: "row" | "col"): Result {
  if (!a.length) return (axis === "row" ? ctx.row : ctx.col) + 1;
  const ref = refOf(a[0], ctx);
  if (!ref) return isErr(a[0].value()) ? a[0].value() : err("#VALUE!");
  const v = a[0].value();
  const m = v instanceof Matrix ? v : Matrix.of(v);
  if (axis === "row") return ref.kind === "cell" || m.height === 1 ? ref.r1 + 1 : new Matrix(m.rows.map((_, i) => [ref.r1 + i + 1]));
  return ref.kind === "cell" || m.width === 1 ? ref.c1 + 1 : new Matrix([Array.from({ length: m.width }, (_, i) => ref.c1 + i + 1)]);
}
def("Lookup", "ROW", "ROW([reference])", "The row number of a reference.", (a, ctx) => position(a, ctx, "row"));
def("Lookup", "COLUMN", "COLUMN([reference])", "The column number of a reference.", (a, ctx) => position(a, ctx, "col"));
def("Lookup", "ROWS", "ROWS(array)", "The number of rows in a range.", wrap((a) => {
  const n = a[0].node;
  if (n.t === "ref" && !n.ref.spill) return Math.abs(n.ref.r2 - n.ref.r1) + 1;
  return matrix(a[0]).height;
}));
def("Lookup", "COLUMNS", "COLUMNS(array)", "The number of columns in a range.", wrap((a) => {
  const n = a[0].node;
  if (n.t === "ref" && !n.ref.spill) return Math.abs(n.ref.c2 - n.ref.c1) + 1;
  return matrix(a[0]).width;
}));
def("Lookup", "ADDRESS", "ADDRESS(row, column, [abs_num])", "A cell address as text.", wrap((a) => {
  const r = int(a[0]), c = int(a[1]), abs = int(a[2], 1);
  if (r < 1 || c < 1) return err("#VALUE!");
  const cr = abs === 1 || abs === 2 ? "$" : "";
  const cc = abs === 1 || abs === 3 ? "$" : "";
  return `${cc}${colName(c - 1)}${cr}${r}`;
}));
def("Lookup", "TRANSPOSE", "TRANSPOSE(array)", "Swaps rows and columns.", wrap((a) => {
  const m = matrix(a[0]);
  return new Matrix(Array.from({ length: m.width }, (_, c) => m.rows.map((r) => r[c])));
}));

// ---------- information ----------

def("Information", "ISBLANK", "ISBLANK(value)", "TRUE if the cell is empty.", lift1((v) => v === null));
def("Information", "ISNUMBER", "ISNUMBER(value)", "TRUE if the value is a number.", lift1((v) => typeof v === "number"));
def("Information", "ISTEXT", "ISTEXT(value)", "TRUE if the value is text.", lift1((v) => typeof v === "string"));
def("Information", "ISNONTEXT", "ISNONTEXT(value)", "TRUE if the value is not text.", lift1((v) => typeof v !== "string"));
def("Information", "ISLOGICAL", "ISLOGICAL(value)", "TRUE if the value is TRUE or FALSE.", lift1((v) => typeof v === "boolean"));
def("Information", "ISERROR", "ISERROR(value)", "TRUE if the value is any error.", lift1((v) => isErr(v)));
def("Information", "ISERR", "ISERR(value)", "TRUE if the value is an error other than #N/A.", lift1((v) => isErr(v) && v.code !== "#N/A"));
def("Information", "ISNA", "ISNA(value)", "TRUE if the value is #N/A.", lift1((v) => isErr(v) && v.code === "#N/A"));
def("Information", "ISEVEN", "ISEVEN(number)", "TRUE if the number is even.", wrap((a) => Math.floor(Math.abs(num(a[0]))) % 2 === 0));
def("Information", "ISODD", "ISODD(number)", "TRUE if the number is odd.", wrap((a) => Math.floor(Math.abs(num(a[0]))) % 2 === 1));
def("Information", "ISFORMULA", "ISFORMULA(reference)", "TRUE if the cell holds a formula.", (a, ctx) => {
  const r = a[0] && refOf(a[0], ctx);
  return r ? ctx.formula(r.sheet ?? ctx.sheet, r.r1, r.c1) !== undefined : err("#VALUE!");
});
def("Information", "NA", "NA()", "The #N/A error.", () => err("#N/A"));
def("Information", "TYPE", "TYPE(value)", "1 number, 2 text, 4 logical, 16 error, 64 array.", (a) => {
  const v = a[0].value();
  if (v instanceof Matrix) return 64;
  return typeof v === "number" || v === null ? 1 : typeof v === "string" ? 2 : typeof v === "boolean" ? 4 : 16;
});
def("Information", "ERROR.TYPE", "ERROR.TYPE(error)", "A number for each error type.", (a) => {
  const v = scalar(a[0].value());
  if (!isErr(v)) return err("#N/A");
  return ({ "#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3, "#REF!": 4, "#NAME?": 5, "#NUM!": 6, "#N/A": 7 } as Record<string, number>)[v.code] ?? 8;
});

// ---------- financial ----------

function pmt(rate: number, nper: number, pv: number, fv = 0, type = 0) {
  if (rate === 0) return -(pv + fv) / nper;
  const f = (1 + rate) ** nper;
  return (-rate * (pv * f + fv)) / ((1 + rate * type) * (f - 1));
}
function fv(rate: number, nper: number, payment: number, pv = 0, type = 0) {
  if (rate === 0) return -(pv + payment * nper);
  const f = (1 + rate) ** nper;
  return -(pv * f + (payment * (1 + rate * type) * (f - 1)) / rate);
}
function ipmt(rate: number, per: number, nper: number, pv: number, fvv = 0, type = 0) {
  const p = pmt(rate, nper, pv, fvv, type);
  if (per === 1 && type === 1) return 0;
  const bal = fv(rate, per - 1 - type, p, pv, type);
  return bal * rate * (type === 1 ? 1 / (1 + rate) : 1);
}

def("Financial", "PMT", "PMT(rate, nper, pv, [fv], [type])", "The payment for a loan with constant payments and interest.", wrap((a) => pmt(num(a[0]), num(a[1]), num(a[2]), num(a[3], 0), num(a[4], 0))));
def("Financial", "FV", "FV(rate, nper, pmt, [pv], [type])", "Future value of an investment.", wrap((a) => fv(num(a[0]), num(a[1]), num(a[2]), num(a[3], 0), num(a[4], 0))));
def("Financial", "PV", "PV(rate, nper, pmt, [fv], [type])", "Present value of an investment.", wrap((a) => {
  const r = num(a[0]), n = num(a[1]), p = num(a[2]), f = num(a[3], 0), t = num(a[4], 0);
  if (r === 0) return -(f + p * n);
  const g = (1 + r) ** n;
  return -(f + (p * (1 + r * t) * (g - 1)) / r) / g;
}));
def("Financial", "NPER", "NPER(rate, pmt, pv, [fv], [type])", "Number of payment periods.", wrap((a) => {
  const r = num(a[0]), p = num(a[1]), v = num(a[2]), f = num(a[3], 0), t = num(a[4], 0);
  if (r === 0) return p === 0 ? err("#NUM!") : -(v + f) / p;
  const x = (p * (1 + r * t) - f * r) / (p * (1 + r * t) + v * r);
  return x <= 0 ? err("#NUM!") : Math.log(x) / Math.log(1 + r);
}));
def("Financial", "IPMT", "IPMT(rate, per, nper, pv, [fv], [type])", "Interest part of a payment.", wrap((a) => ipmt(num(a[0]), num(a[1]), num(a[2]), num(a[3]), num(a[4], 0), num(a[5], 0))));
def("Financial", "PPMT", "PPMT(rate, per, nper, pv, [fv], [type])", "Principal part of a payment.", wrap((a) => {
  const r = num(a[0]), per = num(a[1]), n = num(a[2]), v = num(a[3]), f = num(a[4], 0), t = num(a[5], 0);
  return pmt(r, n, v, f, t) - ipmt(r, per, n, v, f, t);
}));
def("Financial", "RATE", "RATE(nper, pmt, pv, [fv], [type], [guess])", "Interest rate per period.", wrap((a) => {
  const n = num(a[0]), p = num(a[1]), v = num(a[2]), f = num(a[3], 0), t = num(a[4], 0);
  let r = num(a[5], 0.1);
  for (let i = 0; i < 100; i++) {
    const y = fv(r, n, p, v, t) - f;
    const dr = 1e-6;
    const dy = (fv(r + dr, n, p, v, t) - f - y) / dr;
    if (!dy) break;
    const next = r - y / dy;
    if (Math.abs(next - r) < 1e-10) return next;
    r = next;
  }
  return err("#NUM!");
}));
def("Financial", "NPV", "NPV(rate, value1, …)", "Net present value of future cash flows.", wrap((a) => {
  const r = num(a[0]);
  return numbers(a.slice(1)).reduce((acc, x, i) => acc + x / (1 + r) ** (i + 1), 0);
}));
def("Financial", "IRR", "IRR(values, [guess])", "Internal rate of return.", wrap((a) => {
  const xs = numbers([a[0]]);
  let r = num(a[1], 0.1);
  for (let i = 0; i < 100; i++) {
    let npv = 0, d = 0;
    xs.forEach((x, k) => { npv += x / (1 + r) ** k; d -= (k * x) / (1 + r) ** (k + 1); });
    if (!d) break;
    const next = r - npv / d;
    if (Math.abs(next - r) < 1e-10) return next;
    r = next;
  }
  return err("#NUM!");
}));
def("Financial", "SLN", "SLN(cost, salvage, life)", "Straight-line depreciation for one period.", wrap((a) => { const life = num(a[2]); return life === 0 ? err("#DIV/0!") : (num(a[0]) - num(a[1])) / life; }));

