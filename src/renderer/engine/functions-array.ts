// Functions that give or take whole blocks of values: FILTER, SORT, LET, LAMBDA, GROUPBY, PIVOTBY …
import { evalNode, evaluateFormula, refOf, type Arg, type EvalContext } from "./evaluator";
import { FUNCTIONS, bool, chk, def, flat, int, matrix, num, str, val, wrap } from "./functions";
import { tokenize } from "./parser";
import { CellError, Lambda, Matrix, compareValues, err, isErr, scalar, toBool, toNumber, toText, type Result, type Value } from "./values";

const has = (a: Arg | undefined): a is Arg => !!a && a.node.t !== "empty";
const MAX_CELLS = 2_000_000;

function make(h: number, w: number, fn: (r: number, c: number) => Value): Matrix {
  if (h < 1 || w < 1) throw err("#CALC!", "The result is empty.");
  if (h * w > MAX_CELLS) throw err("#NUM!", "The result is too big.");
  return new Matrix(Array.from({ length: h }, (_, r) => Array.from({ length: w }, (_, c) => fn(r, c))));
}
const flip = (m: Matrix) => (m.height ? new Matrix(Array.from({ length: m.width }, (_, c) => m.rows.map((r) => r[c]))) : m);
const some = (rows: Value[][]) => {
  if (!rows.length || !rows[0].length) throw err("#CALC!", "The result is empty.");
  return new Matrix(rows);
};

/** Blank cells sort last, whichever way round the rest go. */
function order(a: Value, b: Value, desc: boolean): number {
  if (a === null || b === null) return a === b ? 0 : a === null ? 1 : -1;
  const c = isErr(a) || isErr(b) ? Number(isErr(a)) - Number(isErr(b)) : compareValues(a, b);
  return desc ? -c : c;
}

// ---------- filter, sort, unique ----------

def("Lookup", "FILTER", "FILTER(array, include, [if_empty])", "The rows (or columns) that meet a condition, e.g. =FILTER(A2:C99, B2:B99>100).", wrap((a) => {
  const m = matrix(a[0]);
  const inc = matrix(a[1]);
  const byCol = inc.height === 1 && inc.width === m.width && !(m.height === 1 && m.width === 1);
  if (!byCol && !(inc.width === 1 && inc.height === m.height)) return err("#VALUE!", "The condition must have the same number of rows as the data.");
  const keep = [...inc.values()].map((v) => chk(toBool(v)));
  const out = byCol ? m.rows.map((r) => r.filter((_, c) => keep[c])) : m.rows.filter((_, r) => keep[r]);
  if (!out.length || !out[0].length) return has(a[2]) ? a[2].value() : err("#CALC!", "Nothing meets the condition. Add a third argument to show something else instead.");
  return new Matrix(out);
}));

def("Lookup", "SORT", "SORT(array, [sort_index], [sort_order], [by_col])", "Sorts a range (order 1 ascending, -1 descending).", wrap((a) => {
  const byCol = bool(a[3]);
  const m = byCol ? flip(matrix(a[0])) : matrix(a[0]);
  const keys = has(a[1]) ? flat([a[1]]).map((v) => chk(toNumber(v))) : [1];
  const dirs = has(a[2]) ? flat([a[2]]).map((v) => chk(toNumber(v))) : [1];
  if (keys.some((k) => k < 1 || k > m.width) || dirs.some((d) => d !== 1 && d !== -1)) return err("#VALUE!");
  const rows = m.rows.map((r, i) => ({ r, i })).sort((x, y) => {
    for (let k = 0; k < keys.length; k++) {
      const j = Math.trunc(keys[k]) - 1;
      const c = order(x.r[j], y.r[j], (dirs[k] ?? dirs[dirs.length - 1]) < 0);
      if (c) return c;
    }
    return x.i - y.i;
  }).map((x) => x.r);
  return byCol ? flip(new Matrix(rows)) : new Matrix(rows);
}));

def("Lookup", "SORTBY", "SORTBY(array, by_array1, [sort_order1], …)", "Sorts a range by the values in another range.", wrap((a) => {
  const m = matrix(a[0]);
  const keys: { v: Value[]; desc: boolean }[] = [];
  for (let i = 1; i < a.length; i += 2) keys.push({ v: [...matrix(a[i]).values()], desc: num(a[i + 1], 1) < 0 });
  const byCol = keys[0] && matrix(a[1]).height === 1 && m.height > 1;
  const src = byCol ? flip(m) : m;
  if (!keys.length || keys.some((k) => k.v.length !== src.height)) return err("#VALUE!");
  const ix = src.rows.map((_, i) => i).sort((x, y) => {
    for (const k of keys) {
      const c = order(k.v[x], k.v[y], k.desc);
      if (c) return c;
    }
    return x - y;
  });
  const out = new Matrix(ix.map((i) => src.rows[i]));
  return byCol ? flip(out) : out;
}));

const rowKey = (r: Value[]) => r.map((v) => (v === null ? "" : typeof v === "string" ? `s${v.toLowerCase()}` : isErr(v) ? `e${v.code}` : `${typeof v}${v}`)).join("\u0001");

def("Lookup", "UNIQUE", "UNIQUE(array, [by_col], [exactly_once])", "The different values in a list.", wrap((a) => {
  const byCol = bool(a[1]);
  const once = bool(a[2]);
  const m = byCol ? flip(matrix(a[0])) : matrix(a[0]);
  const count = new Map<string, number>();
  const keys = m.rows.map(rowKey);
  for (const k of keys) count.set(k, (count.get(k) ?? 0) + 1);
  const seen = new Set<string>();
  const out = some(m.rows.filter((_, i) => {
    if (seen.has(keys[i]) || (once && count.get(keys[i])! > 1)) return false;
    seen.add(keys[i]);
    return true;
  }));
  return byCol ? flip(out) : out;
}));

// ---------- making and reshaping ----------

def("Math", "SEQUENCE", "SEQUENCE(rows, [columns], [start], [step])", "A list of numbers in order.", wrap((a) => {
  const h = int(a[0], 1), w = int(a[1], 1), start = num(a[2], 1), step = num(a[3], 1);
  return make(h, w, (r, c) => start + (r * w + c) * step);
}));
def("Math", "RANDARRAY", "RANDARRAY([rows], [columns], [min], [max], [whole])", "A block of random numbers.", wrap((a, ctx) => {
  const lo = num(a[2], 0), hi = num(a[3], 1), whole = bool(a[4]);
  if (lo > hi) return err("#VALUE!");
  return make(int(a[0], 1), int(a[1], 1), () => (whole ? Math.floor(ctx.random() * (Math.floor(hi) - Math.ceil(lo) + 1)) + Math.ceil(lo) : lo + ctx.random() * (hi - lo)));
}));

function stack(ms: Matrix[], down: boolean): Matrix {
  const src = down ? ms : ms.map(flip);
  const w = Math.max(...src.map((m) => m.width));
  const rows = src.flatMap((m) => m.rows.map((r) => (r.length === w ? r : [...r, ...Array.from({ length: w - r.length }, () => err("#N/A"))])));
  return down ? some(rows) : flip(some(rows));
}
def("Lookup", "VSTACK", "VSTACK(array1, [array2], …)", "Puts ranges one under another.", wrap((a) => stack(a.map(matrix), true)));
def("Lookup", "HSTACK", "HSTACK(array1, [array2], …)", "Puts ranges side by side.", wrap((a) => stack(a.map(matrix), false)));

function line(a: Arg[]): Value[] {
  const m = bool(a[2]) ? flip(matrix(a[0])) : matrix(a[0]);
  const skip = int(a[1], 0);
  return [...m.values()].filter((v) => !((skip & 1 && v === null) || (skip & 2 && isErr(v))));
}
def("Lookup", "TOCOL", "TOCOL(array, [ignore], [by_column])", "Turns a range into one column (ignore 1 skips blanks, 2 errors, 3 both).", wrap((a) => some(line(a).map((v) => [v]))));
def("Lookup", "TOROW", "TOROW(array, [ignore], [by_column])", "Turns a range into one row.", wrap((a) => some([line(a)])));

function wrapList(a: Arg[]): Matrix {
  const v = [...matrix(a[0]).values()];
  const n = int(a[1]);
  if (n < 1) throw err("#NUM!");
  const pad = has(a[2]) ? val(a[2]) : err("#N/A");
  return make(Math.ceil(v.length / n), n, (r, c) => (r * n + c < v.length ? v[r * n + c] : pad));
}
def("Lookup", "WRAPROWS", "WRAPROWS(list, wrap_count, [pad_with])", "Wraps a list into rows.", wrap((a) => wrapList(a)));
def("Lookup", "WRAPCOLS", "WRAPCOLS(list, wrap_count, [pad_with])", "Wraps a list into columns.", wrap((a) => flip(wrapList(a))));

/** Keeps (or leaves out) n items from the start, or from the end when n is negative. */
const cut = <T>(xs: T[], n: number | null, take: boolean) => (n === null ? xs : take ? (n >= 0 ? xs.slice(0, n) : xs.slice(n)) : n >= 0 ? xs.slice(n) : xs.slice(0, n));
for (const take of [true, false]) {
  const name = take ? "TAKE" : "DROP";
  def("Lookup", name, `${name}(array, rows, [columns])`, take ? "Rows or columns from the start (or the end, if negative)." : "Leaves out rows or columns from the start (or the end, if negative).", wrap((a) => {
    const r = has(a[1]) ? int(a[1]) : null;
    const c = has(a[2]) ? int(a[2]) : null;
    return some(cut(matrix(a[0]).rows, r, take).map((x) => cut(x, c, take)));
  }));
}
def("Lookup", "EXPAND", "EXPAND(array, rows, [columns], [pad_with])", "Makes a range bigger, filling the new cells.", wrap((a) => {
  const m = matrix(a[0]);
  const h = has(a[1]) ? int(a[1]) : m.height, w = has(a[2]) ? int(a[2]) : m.width;
  if (h < m.height || w < m.width) return err("#VALUE!");
  const pad = has(a[3]) ? val(a[3]) : err("#N/A");
  return make(h, w, (r, c) => (r < m.height && c < m.width ? m.get(r, c) : pad));
}));

function chosen(args: Arg[], size: number): number[] {
  return flat(args).map((v) => {
    const n = Math.trunc(chk(toNumber(v)));
    if (!n || Math.abs(n) > size) throw err("#VALUE!");
    return n > 0 ? n - 1 : size + n;
  });
}
def("Lookup", "CHOOSECOLS", "CHOOSECOLS(array, col_num1, …)", "Picks columns from a range.", wrap((a) => {
  const m = matrix(a[0]);
  const ix = chosen(a.slice(1), m.width);
  return some(m.rows.map((r) => ix.map((i) => r[i])));
}));
def("Lookup", "CHOOSEROWS", "CHOOSEROWS(array, row_num1, …)", "Picks rows from a range.", wrap((a) => {
  const m = matrix(a[0]);
  return some(chosen(a.slice(1), m.height).map((i) => m.rows[i]));
}));
def("Lookup", "TRIMRANGE", "TRIMRANGE(range, [trim_rows], [trim_cols])", "Leaves out empty rows and columns round the edge of a range.", wrap((a) => {
  const m = matrix(a[0]);
  const tr = int(a[1], 3), tc = int(a[2], 3);
  let r1 = 0, r2 = m.height - 1, c1 = 0, c2 = m.width - 1;
  const emptyRow = (r: number) => m.rows[r].every((v) => v === null);
  const emptyCol = (c: number) => m.rows.every((r) => r[c] === null);
  if (tr & 1) while (r1 <= r2 && emptyRow(r1)) r1++;
  if (tr & 2) while (r2 >= r1 && emptyRow(r2)) r2--;
  if (r1 > r2) return err("#REF!");
  if (tc & 1) while (c1 <= c2 && emptyCol(c1)) c1++;
  if (tc & 2) while (c2 >= c1 && emptyCol(c2)) c2--;
  return new Matrix(m.rows.slice(r1, r2 + 1).map((r) => r.slice(c1, c2 + 1)), m.origin && { ...m.origin, r: m.origin.r + r1, c: m.origin.c + c1 });
}));

def("Text", "TEXTSPLIT", "TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])", "Splits text into columns and rows.", wrap((a) => {
  const text = str(a[0]);
  const skip = bool(a[3]);
  const flags = int(a[4], 0) === 1 ? "gi" : "g";
  const split = (s: string, d: Arg | undefined): string[] => {
    if (!has(d)) return [s];
    const ds = flat([d]).map((v) => chk(toText(v))).filter(Boolean).sort((x, y) => y.length - x.length);
    if (!ds.length) throw err("#VALUE!");
    const parts = s.split(new RegExp(ds.map((x) => x.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|"), flags));
    return skip ? parts.filter((p) => p !== "") : parts;
  };
  const rows = split(text, a[2]).map((r) => split(r, a[1]));
  const w = Math.max(...rows.map((r) => r.length));
  const pad = has(a[5]) ? val(a[5]) : err("#N/A");
  return make(rows.length, w, (r, c) => rows[r][c] ?? pad);
}));

// ---------- references worked out by a formula ----------

def("Lookup", "OFFSET", "OFFSET(reference, rows, cols, [height], [width])", "A range a number of rows and columns away from another.", wrap((a, ctx) => {
  const ref = refOf(a[0], ctx);
  if (!ref) return err("#VALUE!");
  const h = has(a[3]) ? int(a[3]) : ref.r2 - ref.r1 + 1;
  const w = has(a[4]) ? int(a[4]) : ref.c2 - ref.c1 + 1;
  if (!h || !w) return err("#REF!");
  let r1 = ref.r1 + int(a[1], 0), c1 = ref.c1 + int(a[2], 0);
  let r2 = r1 + h - Math.sign(h), c2 = c1 + w - Math.sign(w);
  if (r1 > r2) [r1, r2] = [r2, r1];
  if (c1 > c2) [c1, c2] = [c2, c1];
  return area(ref.sheet ?? ctx.sheet, r1, c1, r2, c2, ctx);
}));
def("Lookup", "INDIRECT", "INDIRECT(ref_text, [a1])", "The reference spelled out by some text, e.g. =INDIRECT(\"B\"&A1).", wrap((a, ctx) => {
  const text = str(a[0]).trim();
  let toks;
  try {
    toks = tokenize(text).filter((t) => t.type !== "ws");
  } catch {
    return err("#REF!");
  }
  if (toks.length === 1 && toks[0].type === "ref") {
    const r = toks[0].ref!;
    if (r.spill) return evalNode({ t: "ref", ref: r }, ctx);
    return area(r.sheet ?? ctx.sheet, Math.min(r.r1, r.r2), Math.min(r.c1, r.c2), Math.max(r.r1, r.r2), Math.max(r.c1, r.c2), ctx);
  }
  const d = toks.length === 1 && toks[0].type === "name" ? ctx.name(text) : null;
  if (d) return typeof d === "string" ? evaluateFormula(d, ctx) : area(d.sheet ?? ctx.sheet, d.r1, d.c1, d.r2, d.c2, ctx);
  return err("#REF!");
}));
function area(sheet: string, r1: number, c1: number, r2: number, c2: number, ctx: EvalContext): Result {
  if (r1 < 0 || c1 < 0 || r2 >= 1048576 || c2 >= 16384 || !ctx.sheetExists(sheet)) return err("#REF!");
  // One cell still remembers where it is, so ROW(OFFSET(…)) works.
  if (r1 === r2 && c1 === c2) return new Matrix([[ctx.cell(sheet, r1, c1)]], { sheet, r: r1, c: c1 });
  return ctx.range(sheet, r1, c1, r2, c2) ?? err("#REF!");
}

// ---------- LET, LAMBDA and friends ----------

const paramName = (a: Arg): string => {
  if (a.node.t !== "name") throw err("#VALUE!", "Names in LET and LAMBDA start with a letter and can't look like a cell, e.g. total or x.");
  return a.node.name.toUpperCase();
};
const quiet = (fn: () => Result): Result => {
  try {
    return fn();
  } catch (e) {
    if (e instanceof CellError) return e;
    throw e;
  }
};

def("Logical", "LET", "LET(name1, value1, [name2, value2], …, calculation)", "Gives names to values so a long formula is easier to read.", wrap((a, ctx) => {
  if (a.length < 3 || a.length % 2 === 0) return err("#VALUE!", "LET needs pairs of names and values, then a calculation.");
  const vars = new Map(ctx.vars);
  const inner = { ...ctx, vars };
  for (let i = 0; i + 1 < a.length; i += 2) {
    const name = paramName(a[i]);
    vars.set(name, quiet(() => evalNode(a[i + 1].node, { ...ctx, vars: new Map(vars) })));
  }
  return evalNode(a[a.length - 1].node, inner);
}));
def("Logical", "LAMBDA", "LAMBDA([parameter1, …], calculation)", "Makes your own function. Give it a name in Name Manager to use it anywhere.", wrap((a, ctx) => {
  if (!a.length) return err("#VALUE!");
  const names = a.slice(0, -1).map(paramName);
  const body = a[a.length - 1].node;
  return new Lambda(names.length, (args) => {
    if (args.length !== names.length) return err("#VALUE!", `This function takes ${names.length} value${names.length === 1 ? "" : "s"}.`);
    const vars = new Map(ctx.vars);
    names.forEach((n, i) => vars.set(n, args[i]));
    return quiet(() => evalNode(body, { ...ctx, vars }));
  });
}));

function lambda(a: Arg | undefined): Lambda {
  const f = a?.value() ?? null;
  const g = f instanceof Matrix ? scalar(f) : f;
  if (g instanceof Lambda) return g;
  throw isErr(g) ? g : err("#VALUE!", "The last argument must be a LAMBDA or the name of a function.");
}
const single = (v: Result): Value => {
  if (v instanceof Matrix && v.width * v.height !== 1) return err("#CALC!", "The LAMBDA must give one value each time.");
  return scalar(v);
};

def("Logical", "MAP", "MAP(array1, [array2], …, lambda)", "Runs a LAMBDA on each value.", wrap((a) => {
  const f = lambda(a[a.length - 1]);
  const ms = a.slice(0, -1).map(matrix);
  return make(Math.max(...ms.map((m) => m.height)), Math.max(...ms.map((m) => m.width)), (r, c) => single(f.call(ms.map((m) => (r < m.height && c < m.width ? m.get(r, c) : err("#N/A"))))));
}));
def("Logical", "REDUCE", "REDUCE(initial_value, array, lambda)", "Combines values into one, e.g. =REDUCE(0, A1:A9, LAMBDA(total, x, total+x)).", wrap((a) => {
  const f = lambda(a[2]);
  let acc: Result = has(a[0]) ? a[0].value() : null;
  for (const v of matrix(a[1]).values()) acc = f.call([acc, v]);
  return acc;
}));
def("Logical", "SCAN", "SCAN(initial_value, array, lambda)", "Like REDUCE, showing every step (a running total, for example).", wrap((a) => {
  const f = lambda(a[2]);
  let acc: Result = has(a[0]) ? a[0].value() : null;
  const m = matrix(a[1]);
  return make(m.height, m.width, (r, c) => single((acc = f.call([acc, m.get(r, c)]))));
}));
def("Logical", "BYROW", "BYROW(array, lambda)", "One result for each row, e.g. =BYROW(B2:E9, SUM).", wrap((a) => {
  const f = lambda(a[1]);
  const m = matrix(a[0]);
  return make(m.height, 1, (r) => single(f.call([new Matrix([m.rows[r]])])));
}));
def("Logical", "BYCOL", "BYCOL(array, lambda)", "One result for each column.", wrap((a) => {
  const f = lambda(a[1]);
  const m = flip(matrix(a[0]));
  return make(1, m.height, (_r, c) => single(f.call([new Matrix(m.rows[c].map((v) => [v]))])));
}));
def("Logical", "MAKEARRAY", "MAKEARRAY(rows, cols, lambda)", "A block worked out from each row and column number.", wrap((a) => {
  const f = lambda(a[2]);
  return make(int(a[0]), int(a[1]), (r, c) => single(f.call([r + 1, c + 1])));
}));

// ---------- GROUPBY and PIVOTBY ----------

def("Math", "PERCENTOF", "PERCENTOF(subset, all)", "The share a subset makes of the whole.", wrap((a, ctx) => {
  const all = FUNCTIONS.SUM([a[1]], ctx);
  const part = FUNCTIONS.SUM([a[0]], ctx);
  if (isErr(all)) return all;
  if (isErr(part)) return part;
  return all === 0 ? err("#DIV/0!") : (part as number) / (all as number);
}));

interface Line {
  labels: Value[];
  rows: number[];
  /** 0 for an ordinary line, 1 for a subtotal, 2 for the grand total. */
  total: 0 | 1 | 2;
}

/** Puts rows into groups by one or more fields, in order, with totals. */
function groups(fields: Matrix, rows: number[], sort: number[], depth: number, worth: (rows: number[], valueCol: number) => Value): Line[] {
  const n = fields.width;
  const out: Line[] = [];
  const top = depth < 0;
  const walk = (level: number, ids: number[], labels: Value[]) => {
    const map = new Map<string, { label: Value; ids: number[] }>();
    for (const i of ids) {
      const v = fields.get(i, level);
      const k = rowKey([v]);
      const g = map.get(k);
      if (g) g.ids.push(i);
      else map.set(k, { label: v ?? "", ids: [i] });
    }
    const list = [...map.values()].sort((x, y) => {
      for (const s of sort) {
        const j = Math.abs(s) - 1;
        const c = j === level ? order(x.label, y.label, s < 0) : j >= n ? order(worth(x.ids, j - n), worth(y.ids, j - n), s < 0) : 0;
        if (c) return c;
      }
      return order(x.label, y.label, false);
    });
    for (const g of list) {
      const own = [...labels, g.label];
      if (level === n - 1) {
        out.push({ labels: own, rows: g.ids, total: 0 });
        continue;
      }
      const sub: Line | null = Math.abs(depth) > level + 1 ? { labels: [...own, ...Array.from({ length: n - own.length }, () => "")], rows: g.ids, total: 1 } : null;
      if (sub && top) out.push(sub);
      walk(level + 1, g.ids, own);
      if (sub && !top) out.push(sub);
    }
  };
  walk(0, rows, []);
  if (depth) {
    const all: Line = { labels: [Math.abs(depth) > 1 ? "Grand Total" : "Total", ...Array.from({ length: n - 1 }, () => "")], rows, total: 2 };
    if (top) out.unshift(all);
    else out.push(all);
  }
  return out;
}

const titles: Record<string, string> = { SUM: "Sum", COUNT: "Count", COUNTA: "Count", AVERAGE: "Average", MAX: "Max", MIN: "Min", PRODUCT: "Product", MEDIAN: "Median", PERCENTOF: "% of total" };

/** What GROUPBY and PIVOTBY share: reading the fields, headings, filter and functions. */
function summary(rowsArg: Arg, valuesArg: Arg, fnArg: Arg, headersArg: Arg | undefined, filterArg: Arg | undefined) {
  const fields = matrix(rowsArg);
  const values = matrix(valuesArg);
  if (fields.height !== values.height) throw err("#VALUE!", "The fields and the values need the same number of rows.");
  const fv = fnArg.value();
  const fns = (fv instanceof Matrix ? [...fv.values()] : [fv]).map((f) => (f instanceof Lambda ? f : (() => { throw isErr(f) ? f : err("#VALUE!"); })()));
  const auto = !has(headersArg);
  const looks = values.height > 1 && typeof values.get(0, 0) === "string" && typeof values.get(1, 0) === "number";
  const mode = auto ? (looks ? 1 : 0) : int(headersArg);
  const headed = mode === 1 || mode === 3;
  const several = values.width * fns.length > 1 || fields.width > 1;
  const show = mode === 3 || mode === 2 || (auto && looks && several);
  let rows = Array.from({ length: fields.height - (headed ? 1 : 0) }, (_, i) => i + (headed ? 1 : 0));
  if (has(filterArg)) {
    const f = [...matrix(filterArg).values()];
    const skip = f.length === rows.length ? (headed ? 1 : 0) : f.length === fields.height ? 0 : -1;
    if (skip < 0) throw err("#VALUE!", "The filter needs the same number of rows as the fields.");
    rows = rows.filter((i) => toBool(f[i - skip]) === true);
  }
  if (!rows.length) throw err("#CALC!", "There is nothing to summarise.");
  const calc = (ids: number[], valueCol: number, f: Lambda, all: number[]): Value => {
    if (!ids.length) return "";
    const pick = (list: number[]) => new Matrix(list.map((i) => [values.get(i, valueCol)]));
    return single(f.arity === 2 || f.fn === "PERCENTOF" ? f.call([pick(ids), pick(all)]) : f.call([pick(ids)]));
  };
  const valueName = (j: number, f: Lambda) => {
    const base = headed ? values.get(0, j) ?? "" : `Value ${j + 1}`;
    if (fns.length === 1) return base;
    const t = titles[f.fn ?? ""] ?? f.fn ?? "Custom";
    return values.width === 1 ? t : `${t} of ${isErr(base) ? base.code : base}`;
  };
  const cols = Array.from({ length: values.width }, (_, j) => fns.map((f) => ({ j, f }))).flat();
  return { fields, values, fns, rows, headed, show, calc, valueName, cols };
}
const sorts = (a: Arg | undefined, dflt: number[]) => (has(a) ? flat([a]).map((v) => Math.trunc(chk(toNumber(v)))) : dflt);

def("Data", "GROUPBY", "GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array])", "A live summary table, e.g. =GROUPBY(A1:A99, C1:C99, SUM, 3).", wrap((a) => {
  const s = summary(a[0], a[1], a[2], a[3], a[6]);
  const n = s.fields.width;
  const depth = has(a[4]) ? int(a[4]) : n > 1 ? 2 : 1;
  const lines = groups(s.fields, s.rows, sorts(a[5], []), depth, (ids, k) => { const c = s.cols[k]; if (!c) throw err("#VALUE!"); return s.calc(ids, c.j, c.f, s.rows); });
  const out: Value[][] = lines.map((l) => [...l.labels, ...s.cols.map((c) => s.calc(l.rows, c.j, c.f, s.rows))]);
  if (s.show) out.unshift([...Array.from({ length: n }, (_, j) => (s.headed ? s.fields.get(0, j) : `Row Field ${j + 1}`)), ...s.cols.map((c) => s.valueName(c.j, c.f))]);
  return new Matrix(out);
}));

def("Data", "PIVOTBY", "PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to])", "A live pivot table: one field down the side, another across the top.", wrap((a) => {
  const s = summary(a[0], a[2], a[3], a[4], a[9]);
  const across = matrix(a[1]);
  if (across.height !== s.fields.height) return err("#VALUE!");
  const n = s.fields.width;
  const rel = int(a[10], 0);
  const worth = (ids: number[], k: number) => { const c = s.cols[k]; if (!c) throw err("#VALUE!"); return s.calc(ids, c.j, c.f, s.rows); };
  const lines = groups(s.fields, s.rows, sorts(a[6], []), has(a[5]) ? int(a[5]) : n > 1 ? 2 : 1, worth);
  const heads = groups(across, s.rows, sorts(a[8], []), has(a[7]) ? int(a[7]) : across.width > 1 ? 2 : 1, worth);
  const sets = heads.map((h) => new Set(h.rows));
  const out: Value[][] = [];
  const names = Array.from({ length: n }, (_, j) => (s.headed ? s.fields.get(0, j) ?? "" : `Row Field ${j + 1}`));
  const valueRow = s.cols.length > 1;
  for (let j = 0; j < across.width; j++) {
    const corner = s.show && !valueRow && j === across.width - 1 ? names : names.map(() => "" as Value);
    out.push([...corner, ...heads.flatMap((h) => s.cols.map(() => h.labels[j]))]);
  }
  if (valueRow) out.push([...(s.show ? names : names.map(() => "" as Value)), ...heads.flatMap(() => s.cols.map((c) => s.valueName(c.j, c.f)))]);
  for (const l of lines) {
    out.push([...l.labels, ...heads.flatMap((h, i) => {
      const ids = l.rows.filter((r) => sets[i].has(r));
      const all = rel === 1 ? l.rows : rel === 2 ? s.rows : h.rows;
      return s.cols.map((c) => s.calc(ids, c.j, c.f, all));
    })]);
  }
  return new Matrix(out);
}));

// ---------- matrices ----------

function numeric(m: Matrix): number[][] {
  return m.rows.map((r) => r.map((v) => { if (isErr(v)) throw v; if (typeof v !== "number") throw err("#VALUE!"); return v; }));
}
def("Math", "MMULT", "MMULT(array1, array2)", "Multiplies two matrices.", wrap((a) => {
  const x = numeric(matrix(a[0])), y = numeric(matrix(a[1]));
  if (x[0].length !== y.length) return err("#VALUE!");
  return make(x.length, y[0].length, (r, c) => x[r].reduce((t, v, k) => t + v * y[k][c], 0));
}));
def("Math", "MUNIT", "MUNIT(size)", "The identity matrix.", wrap((a) => make(int(a[0]), int(a[0]), (r, c) => (r === c ? 1 : 0))));
/** Gauss-Jordan elimination: gives the determinant and the inverse together. */
function solve(m: number[][]): { det: number; inv: number[][] } {
  const n = m.length;
  if (m.some((r) => r.length !== n)) throw err("#VALUE!");
  const x = m.map((r, i) => [...r, ...r.map((_, j) => (i === j ? 1 : 0))]);
  let det = 1;
  for (let c = 0; c < n; c++) {
    let p = c;
    for (let r = c + 1; r < n; r++) if (Math.abs(x[r][c]) > Math.abs(x[p][c])) p = r;
    if (Math.abs(x[p][c]) < 1e-14) return { det: 0, inv: [] };
    if (p !== c) { [x[p], x[c]] = [x[c], x[p]]; det = -det; }
    det *= x[c][c];
    const d = x[c][c];
    x[c] = x[c].map((v) => v / d);
    for (let r = 0; r < n; r++) if (r !== c && x[r][c]) { const f = x[r][c]; x[r] = x[r].map((v, k) => v - f * x[c][k]); }
  }
  return { det, inv: x.map((r) => r.slice(n)) };
}
def("Math", "MDETERM", "MDETERM(array)", "The determinant of a matrix.", wrap((a) => solve(numeric(matrix(a[0]))).det));
def("Math", "MINVERSE", "MINVERSE(array)", "The inverse of a matrix.", wrap((a) => {
  const { det, inv } = solve(numeric(matrix(a[0])));
  return det === 0 ? err("#NUM!") : new Matrix(inv);
}));

