// Makes one-value functions work on ranges: =LEFT(A1:A9, 3) gives nine results, as in Excel.
import { FUNCTIONS } from "./functions";
import { argOf, intersect, type Arg, type EvalContext, type Fn } from "./evaluator";
import { CellError, Lambda, Matrix, err, scalar, type Result, type Value } from "./values";

/** Runs fn once for each position when any of the arguments picked out by `which` has several values. */
export function spread(fn: Fn, which: (i: number) => boolean): Fn {
  return (args, ctx) => {
    let h = 1, w = 1, many = false;
    const vals: (Matrix | null)[] = args.map((a, i) => {
      if (a.node.t === "empty" || !which(i)) return null;
      const v = a.value();
      if (!(v instanceof Matrix)) return null;
      many = true;
      h = Math.max(h, v.height);
      w = Math.max(w, v.width);
      return v;
    });
    if (!many) return fn(args, ctx);
    // Older workbooks: a range where one value is expected means the cell on this row or column.
    if (ctx.implicit) return fn(args.map((a, i) => (vals[i] && a.node.t === "ref" ? argOf(intersect(vals[i]!, ctx)) : a)), ctx);
    const at = (m: Matrix, r: number, c: number): Value => {
      const rr = m.height === 1 ? 0 : r;
      const cc = m.width === 1 ? 0 : c;
      return rr < m.height && cc < m.width ? m.get(rr, cc) : err("#N/A");
    };
    const rows: Value[][] = [];
    for (let r = 0; r < h; r++) {
      const line: Value[] = [];
      for (let c = 0; c < w; c++) line.push(scalar(one(fn, args.map((a, i) => (vals[i] ? argOf(at(vals[i]!, r, c)) : a)), ctx)));
      rows.push(line);
    }
    return new Matrix(rows);
  };
}

function one(fn: Fn, args: Arg[], ctx: EvalContext): Result {
  try {
    return fn(args, ctx);
  } catch (e) {
    if (e instanceof CellError && !(e instanceof Lambda)) return e;
    throw e;
  }
}

const EVERY = [
  "SQRT", "POWER", "EXP", "LN", "LOG10", "LOG", "MOD", "TRUNC", "ROUND", "ROUNDUP", "ROUNDDOWN", "MROUND", "CEILING", "CEILING.MATH", "FLOOR", "FLOOR.MATH", "EVEN", "ODD",
  "SIGN", "FACT", "COMBIN", "QUOTIENT", "DEGREES", "RADIANS", "SIN", "COS", "TAN", "ASIN", "ACOS", "ATAN", "ATAN2", "RANDBETWEEN",
  "LEFT", "RIGHT", "MID", "SUBSTITUTE", "REPLACE", "FIND", "SEARCH", "REPT", "EXACT", "CHAR", "CODE", "UNICHAR", "UNICODE", "NUMBERVALUE", "TEXT", "FIXED", "DOLLAR", "TEXTBEFORE", "TEXTAFTER", "CONCATENATE",
  "DATE", "TIME", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY", "WEEKNUM", "ISOWEEKNUM", "EDATE", "EOMONTH", "DAYS", "DAYS360", "DATEDIF", "DATEVALUE", "TIMEVALUE", "YEARFRAC",
  "ISEVEN", "ISODD", "ERROR.TYPE", "ADDRESS", "PMT", "FV", "PV", "NPER", "IPMT", "PPMT", "SLN", "EFFECT", "NOMINAL",
  "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "REGEXTEST", "REGEXREPLACE", "BASE", "DECIMAL", "ROMAN", "ARABIC", "CONVERT",
  "DEC2BIN", "DEC2HEX", "DEC2OCT", "BIN2DEC", "HEX2DEC", "OCT2DEC", "BITAND", "BITOR", "BITXOR", "SINH", "COSH", "TANH", "PERMUT", "COMBINA", "SQRTPI",
];

/** Functions where only some arguments are single values. */
const SOME: Record<string, (i: number) => boolean> = {
  VLOOKUP: (i) => i === 0 || i === 2,
  HLOOKUP: (i) => i === 0 || i === 2,
  XLOOKUP: (i) => i === 0,
  MATCH: (i) => i === 0,
  XMATCH: (i) => i === 0,
  INDEX: (i) => i > 0,
  LARGE: (i) => i === 1,
  SMALL: (i) => i === 1,
  PERCENTILE: (i) => i === 1,
  "PERCENTILE.INC": (i) => i === 1,
  "PERCENTILE.EXC": (i) => i === 1,
  QUARTILE: (i) => i === 1,
  "QUARTILE.INC": (i) => i === 1,
  RANK: (i) => i === 0,
  "RANK.EQ": (i) => i === 0,
  "RANK.AVG": (i) => i === 0,
  COUNTIF: (i) => i === 1,
  SUMIF: (i) => i === 1,
  AVERAGEIF: (i) => i === 1,
  COUNTIFS: (i) => i % 2 === 1,
  SUMIFS: (i) => i > 0 && i % 2 === 0,
  AVERAGEIFS: (i) => i > 0 && i % 2 === 0,
  MINIFS: (i) => i > 0 && i % 2 === 0,
  MAXIFS: (i) => i > 0 && i % 2 === 0,
  NETWORKDAYS: (i) => i < 2,
  WORKDAY: (i) => i < 2,
  "NETWORKDAYS.INTL": (i) => i < 2,
  "WORKDAY.INTL": (i) => i < 2,
  FORECAST: (i) => i === 0,
  "FORECAST.LINEAR": (i) => i === 0,
};

export function liftScalars() {
  for (const n of EVERY) if (FUNCTIONS[n]) FUNCTIONS[n] = spread(FUNCTIONS[n], () => true);
  for (const [n, which] of Object.entries(SOME)) if (FUNCTIONS[n]) FUNCTIONS[n] = spread(FUNCTIONS[n], which);
  // IFS and SWITCH only work out the branches they need, unless the first test is a range.
  for (const n of ["IFS", "SWITCH"]) {
    const plain = FUNCTIONS[n];
    const each = spread(plain, () => true);
    FUNCTIONS[n] = (args, ctx) => (args[0]?.value() instanceof Matrix ? each(args, ctx) : plain(args, ctx));
  }
}
