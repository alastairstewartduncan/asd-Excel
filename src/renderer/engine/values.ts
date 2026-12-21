// Cell values, errors, type coercion and Excel date serial numbers.

export type ErrorCode = "#DIV/0!" | "#VALUE!" | "#REF!" | "#NAME?" | "#N/A" | "#NUM!" | "#NULL!" | "#CIRC!" | "#CALC!" | "#SPILL!";

export class CellError {
  constructor(public code: ErrorCode, public message?: string) {}
  toString() {
    return this.code;
  }
}

export const ERRORS: ErrorCode[] = ["#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#CIRC!", "#CALC!", "#SPILL!"];

/** A plain value as stored in a cell. null means empty. */
export type Scalar = number | string | boolean | null;
/** The result of evaluating something. */
export type Value = Scalar | CellError;

/** A 2-D block of values (a range or an array). */
export class Matrix {
  constructor(public rows: Value[][], public origin?: { sheet: string; r: number; c: number }) {}
  get height() {
    return this.rows.length;
  }
  get width() {
    return this.rows[0]?.length ?? 0;
  }
  get(r: number, c: number): Value {
    return this.rows[r]?.[c] ?? null;
  }
  *values(): Generator<Value> {
    for (const row of this.rows) for (const v of row) yield v;
  }
  static of(v: Value) {
    return new Matrix([[v]]);
  }
}

export type Result = Value | Matrix;

/**
 * A function made with LAMBDA. It is a kind of error value because that is how a cell shows a
 * LAMBDA that hasn't been called (#CALC!), so every function that meets one by mistake reports it.
 */
export class Lambda extends CellError {
  constructor(public arity: number, public call: (args: Result[]) => Result, public fn?: string) {
    super("#CALC!", "This LAMBDA needs to be called with values, e.g. =LAMBDA(x, x*2)(5).");
  }
}

export const err = (code: ErrorCode, message?: string) => new CellError(code, message);
export const isErr = (v: unknown): v is CellError => v instanceof CellError;

/** First value of a matrix, or the value itself. */
export function scalar(v: Result): Value {
  if (v instanceof Matrix) return v.width && v.height ? v.get(0, 0) : null;
  return v;
}

export function toNumber(v: Value): number | CellError {
  if (v instanceof CellError) return v;
  if (v === null) return 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  const t = v.trim();
  if (t === "") return 0;
  const n = parseNumberText(t);
  return n === null ? err("#VALUE!") : n;
}

/** Turns text such as "1,234.5", "£12", "15%" or "01/02/2024" into a number. */
export function parseNumberText(text: string): number | null {
  let t = text.trim();
  if (!t) return null;
  let pct = false;
  if (t.endsWith("%")) {
    pct = true;
    t = t.slice(0, -1).trim();
  }
  let neg = false;
  if (/^\(.*\)$/.test(t)) {
    neg = true;
    t = t.slice(1, -1).trim();
  }
  if (t.startsWith("-")) {
    neg = !neg;
    t = t.slice(1).trim();
  } else if (t.startsWith("+")) t = t.slice(1).trim();
  t = t.replace(/^[£$€¥]\s?/, "");
  if (t.startsWith("-")) {
    neg = !neg;
    t = t.slice(1);
  }
  if (/^(\d{1,3}(,\d{3})+|\d+)?(\.\d+)?([eE][+-]?\d+)?$/.test(t) && /\d/.test(t)) {
    let n = parseFloat(t.replace(/,/g, ""));
    if (neg) n = -n;
    if (pct) n /= 100;
    return n;
  }
  if (!pct && !neg) {
    const d = parseDateText(text.trim());
    if (d !== null) return d;
  }
  return null;
}

export function toText(v: Value): string | CellError {
  if (v instanceof CellError) return v;
  if (v === null) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "number") return formatGeneralNumber(v);
  return v;
}

export function toBool(v: Value): boolean | CellError {
  if (v instanceof CellError) return v;
  if (v === null) return false;
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  const t = v.trim().toUpperCase();
  if (t === "TRUE") return true;
  if (t === "FALSE") return false;
  return err("#VALUE!");
}

/** Excel's "General" display of a number: up to 11 significant characters. */
export function formatGeneralNumber(n: number, width = 11): string {
  if (!isFinite(n)) return "#NUM!";
  if (n === 0) return "0";
  const abs = Math.abs(n);
  if (abs >= 1e11 || abs < 1e-9) {
    let s = n.toExponential(5);
    s = s.replace(/\.?0+e/, "e").replace("e+", "E+").replace("e-", "E-");
    s = s.replace(/E([+-])(\d)$/, "E$10$2");
    return s;
  }
  const intDigits = Math.max(1, Math.floor(Math.log10(abs)) + 1);
  const decimals = Math.max(0, Math.min(10, width - intDigits - (n < 0 ? 1 : 0) - 1));
  let s = n.toFixed(decimals);
  if (s.includes(".")) s = s.replace(/0+$/, "").replace(/\.$/, "");
  if (s === "-0") s = "0";
  return s;
}

// ---------- dates ----------
// Excel stores dates as days since 30 Dec 1899 (with the 1900 leap-year bug for dates before March 1900).

const MS_PER_DAY = 86400000;
const EPOCH = Date.UTC(1899, 11, 30);

export function dateToSerial(y: number, m: number, d: number): number {
  // m is 1-based; JS handles overflow (month 13, day 0) like Excel does.
  const ms = Date.UTC(y, m - 1, d);
  let serial = Math.round((ms - EPOCH) / MS_PER_DAY);
  if (serial < 61) serial -= 1; // before 1 March 1900 Excel counts the fictional 29 Feb 1900
  if (y === 1900 && m === 2 && d === 29) serial = 60;
  return serial;
}

export interface DateParts {
  y: number;
  m: number;
  d: number;
  h: number;
  min: number;
  s: number;
  ms: number;
  /** 0 = Sunday */
  dow: number;
}

export function serialToParts(serial: number): DateParts {
  let whole = Math.floor(serial);
  let frac = serial - whole;
  // Round to the nearest millisecond to avoid 59.9999 seconds.
  let msOfDay = Math.round(frac * MS_PER_DAY);
  if (msOfDay >= MS_PER_DAY) {
    whole += 1;
    msOfDay -= MS_PER_DAY;
  }
  frac = msOfDay;
  if (whole === 60) return { y: 1900, m: 2, d: 29, ...time(frac), dow: 3 };
  const days = whole < 60 ? whole + 1 : whole;
  const dt = new Date(EPOCH + days * MS_PER_DAY);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(), ...time(frac), dow: dt.getUTCDay() };
}

function time(ms: number) {
  const h = Math.floor(ms / 3600000);
  const min = Math.floor((ms % 3600000) / 60000);
  const s = Math.floor((ms % 60000) / 1000);
  return { h, min, s, ms: ms % 1000 };
}

export function nowSerial(): number {
  const d = new Date();
  const local = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds(), d.getMilliseconds());
  return (local - EPOCH) / MS_PER_DAY;
}

export function todaySerial(): number {
  const d = new Date();
  return dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate());
}

const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

function monthFromName(s: string): number {
  const i = MONTHS.indexOf(s.slice(0, 3).toLowerCase());
  return i >= 0 ? i + 1 : 0;
}

function validDate(y: number, m: number, d: number) {
  if (m < 1 || m > 12 || d < 1) return false;
  const dim = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return d <= dim;
}

function fullYear(y: string) {
  const n = parseInt(y, 10);
  if (y.length <= 2) return n < 30 ? 2000 + n : 1900 + n;
  return n;
}

/** Parses a time of day such as "9:30", "14:05:10" or "2:30 pm" into a day fraction. */
export function parseTimeText(t: string): number | null {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*(am|pm|a|p)?$/i.exec(t.trim());
  if (!m) return null;
  let h = +m[1];
  const min = +m[2];
  const s = m[3] ? parseFloat(m[3]) : 0;
  if (m[4]) {
    const pm = m[4].toLowerCase().startsWith("p");
    if (h > 12) return null;
    if (h === 12) h = 0;
    if (pm) h += 12;
  }
  if (min > 59 || s >= 60) return null;
  return (h * 3600 + min * 60 + s) / 86400;
}

/**
 * Parses dates the way a UK user types them: 25/12/2024, 25-12-24, 25 Dec 2024, Dec 25 2024,
 * 2024-12-25 (ISO), with an optional time after a space.
 */
export function parseDateText(text: string): number | null {
  const t = text.trim();
  if (!t) return null;
  const tm = parseTimeText(t);
  if (tm !== null) return tm;
  let m = /^(.*?)[ T](\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:am|pm)?)$/i.exec(t);
  if (m) {
    const d = parseDateOnly(m[1].trim());
    const tt = parseTimeText(m[2]);
    if (d !== null && tt !== null) return d + tt;
  }
  return parseDateOnly(t);

  function parseDateOnly(s: string): number | null {
    let y: number, mo: number, d: number;
    if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s))) [y, mo, d] = [+m[1], +m[2], +m[3]];
    else if ((m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2}|\d{4})$/.exec(s))) [d, mo, y] = [+m[1], +m[2], fullYear(m[3])];
    else if ((m = /^(\d{1,2})[\s/-]([A-Za-z]{3,9})[\s/,-]+(\d{2}|\d{4})$/.exec(s))) [d, mo, y] = [+m[1], monthFromName(m[2]), fullYear(m[3])];
    else if ((m = /^([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(\d{4})$/.exec(s))) [mo, d, y] = [monthFromName(m[1]), +m[2], +m[3]];
    else if ((m = /^(\d{1,2})[\s-]([A-Za-z]{3,9})$/.exec(s))) [d, mo, y] = [+m[1], monthFromName(m[2]), new Date().getFullYear()];
    else if ((m = /^(\d{1,2})\/(\d{1,2})$/.exec(s))) [d, mo, y] = [+m[1], +m[2], new Date().getFullYear()];
    else return null;
    if (!mo || !validDate(y, mo, d)) return null;
    return dateToSerial(y, mo, d);
  }
}

/** Compares two values the way Excel's sort and comparison operators do. */
export function compareValues(a: Value, b: Value, caseSensitive = false): number {
  const rank = (v: Value) => (v === null ? 0 : typeof v === "number" ? 1 : typeof v === "string" ? 2 : typeof v === "boolean" ? 3 : 4);
  const ra = rank(a);
  const rb = rank(b);
  if (a === null && b === null) return 0;
  // Blank compares as 0 or "" against the other side.
  if (a === null) return compareValues(typeof b === "string" ? "" : typeof b === "boolean" ? false : 0, b);
  if (b === null) return compareValues(a, typeof a === "string" ? "" : typeof a === "boolean" ? false : 0);
  if (ra !== rb) return ra - rb;
  if (typeof a === "number") {
    if (a === b) return 0;
    if (Number.isInteger(a) && Number.isInteger(b)) return a - (b as number);
    // Compare to 15 significant digits so 0.1+0.2 equals 0.3, as in Excel.
    const x = +a.toPrecision(15);
    const y = +(b as number).toPrecision(15);
    return x < y ? -1 : x > y ? 1 : 0;
  }
  if (typeof a === "string") {
    const x = caseSensitive ? a : a.toLowerCase();
    const y = caseSensitive ? (b as string) : (b as string).toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  if (typeof a === "boolean") return Number(a) - Number(b as boolean);
  return 0;
}
