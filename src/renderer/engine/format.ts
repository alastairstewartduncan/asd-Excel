// Excel number format codes ("#,##0.00", "dd/mm/yyyy", "0%", "£#,##0.00;[Red]-£#,##0.00" …)
// and turning what the user types into a value plus a format.
import { CellError, formatGeneralNumber, parseDateText, parseTimeText, serialToParts, type Value } from "./values";

export interface Formatted {
  text: string;
  color?: string;
}

const COLORS: Record<string, string> = {
  black: "#000000", blue: "#0000ff", cyan: "#00ffff", green: "#008000", magenta: "#ff00ff", red: "#ff0000", white: "#ffffff", yellow: "#ffff00",
};

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

interface Section {
  tokens: Tok[];
  color?: string;
  cond?: { op: string; v: number };
  isDate: boolean;
  isText: boolean;
  hasNumber: boolean;
}

type Tok =
  | { k: "lit"; s: string }
  | { k: "digit"; c: "0" | "#" | "?" }
  | { k: "dot" }
  | { k: "comma" }
  | { k: "pct" }
  | { k: "exp"; sign: "+" | "-" }
  | { k: "slash" }
  | { k: "text" }
  | { k: "date"; s: string }
  | { k: "ampm"; s: string }
  | { k: "elapsed"; s: string };

const sectionCache = new Map<string, Section[]>();

function splitSections(fmt: string): string[] {
  const out: string[] = [];
  let cur = "";
  let q = false;
  let br = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === "\\" && !q) {
      cur += ch + (fmt[i + 1] ?? "");
      i++;
      continue;
    }
    if (ch === '"') q = !q;
    else if (!q && ch === "[") br = true;
    else if (!q && ch === "]") br = false;
    if (ch === ";" && !q && !br) {
      out.push(cur);
      cur = "";
    } else cur += ch;
  }
  out.push(cur);
  return out;
}

function parseSection(src: string): Section {
  const tokens: Tok[] = [];
  let color: string | undefined;
  let cond: Section["cond"];
  let i = 0;
  const lower = src.toLowerCase();
  while (i < src.length) {
    const ch = src[i];
    const rest = lower.slice(i);
    if (ch === '"') {
      const j = src.indexOf('"', i + 1);
      tokens.push({ k: "lit", s: src.slice(i + 1, j < 0 ? src.length : j) });
      i = j < 0 ? src.length : j + 1;
      continue;
    }
    if (ch === "\\") {
      tokens.push({ k: "lit", s: src[i + 1] ?? "" });
      i += 2;
      continue;
    }
    if (ch === "_") {
      tokens.push({ k: "lit", s: " " });
      i += 2;
      continue;
    }
    if (ch === "*") {
      // Repeat-to-fill: shown once when it's a space, otherwise ignored.
      if (src[i + 1] === " ") tokens.push({ k: "lit", s: " " });
      i += 2;
      continue;
    }
    if (ch === "[") {
      const j = src.indexOf("]", i);
      const inner = src.slice(i + 1, j < 0 ? src.length : j);
      i = j < 0 ? src.length : j + 1;
      const il = inner.toLowerCase();
      if (COLORS[il]) color = COLORS[il];
      else if (/^color\s*\d+$/.test(il)) color = undefined;
      else if (/^(h+|m+|s+)$/.test(il)) tokens.push({ k: "elapsed", s: il });
      else if (inner.startsWith("$")) tokens.push({ k: "lit", s: inner.slice(1).split("-")[0] });
      else {
        const m = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/.exec(inner);
        if (m) cond = { op: m[1], v: parseFloat(m[2]) };
      }
      continue;
    }
    if (rest.startsWith("am/pm") || rest.startsWith("a/p")) {
      const len = rest.startsWith("am/pm") ? 5 : 3;
      tokens.push({ k: "ampm", s: src.slice(i, i + len) });
      i += len;
      continue;
    }
    if ("ymdhs".includes(ch.toLowerCase()) && !(ch.toLowerCase() === "e")) {
      let j = i;
      while (j < src.length && src[j].toLowerCase() === ch.toLowerCase()) j++;
      tokens.push({ k: "date", s: lower.slice(i, j) });
      i = j;
      continue;
    }
    if (ch === "0" || ch === "#" || ch === "?") {
      tokens.push({ k: "digit", c: ch });
      i++;
      continue;
    }
    if (ch === ".") {
      // ".0" after seconds is fractional seconds; handled as a date token.
      const prev = tokens[tokens.length - 1];
      if (prev && prev.k === "date" && prev.s.startsWith("s") && src[i + 1] === "0") {
        let j = i + 1;
        while (src[j] === "0") j++;
        tokens.push({ k: "date", s: "." + "0".repeat(j - i - 1) });
        i = j;
        continue;
      }
      tokens.push({ k: "dot" });
      i++;
      continue;
    }
    if (ch === ",") {
      tokens.push({ k: "comma" });
      i++;
      continue;
    }
    if (ch === "%") {
      tokens.push({ k: "pct" });
      i++;
      continue;
    }
    if ((ch === "E" || ch === "e") && (src[i + 1] === "+" || src[i + 1] === "-")) {
      tokens.push({ k: "exp", sign: src[i + 1] as "+" | "-" });
      i += 2;
      continue;
    }
    if (ch === "/") {
      tokens.push({ k: "slash" });
      i++;
      continue;
    }
    if (ch === "@") {
      tokens.push({ k: "text" });
      i++;
      continue;
    }
    tokens.push({ k: "lit", s: ch });
    i++;
  }
  // "m" after an hour or before seconds means minutes.
  const dateToks = tokens.filter((t): t is { k: "date"; s: string } => t.k === "date" || t.k === "elapsed");
  dateToks.forEach((t, idx) => {
    if (t.s[0] !== "m" || t.s.length > 2 || (t as Tok).k !== "date") return;
    const prev = dateToks[idx - 1];
    const next = dateToks[idx + 1];
    if ((prev && prev.s[0] === "h") || (next && next.s[0] === "s")) t.s = t.s.replace(/m/g, "M");
  });
  const isDate = tokens.some((t) => t.k === "date" || t.k === "ampm" || t.k === "elapsed");
  return {
    tokens,
    color,
    cond,
    isDate,
    isText: tokens.some((t) => t.k === "text"),
    hasNumber: tokens.some((t) => t.k === "digit"),
  };
}

function sections(fmt: string): Section[] {
  let s = sectionCache.get(fmt);
  if (!s) {
    s = splitSections(fmt).map(parseSection);
    if (sectionCache.size > 2000) sectionCache.clear();
    sectionCache.set(fmt, s);
  }
  return s;
}

export function isDateFormat(fmt: string | undefined): boolean {
  if (!fmt || fmt.toLowerCase() === "general") return false;
  return sections(fmt)[0].isDate;
}

export function isTextFormat(fmt: string | undefined): boolean {
  return fmt === "@";
}

/** Formats a value for display with an Excel format code. */
export function formatValue(v: Value, fmt?: string): Formatted {
  if (v === null) return { text: "" };
  if (v instanceof CellError) return { text: v.code };
  if (typeof v === "boolean") return { text: v ? "TRUE" : "FALSE" };
  const f = !fmt || fmt.toLowerCase() === "general" ? "" : fmt;
  if (typeof v === "string") {
    if (!f) return { text: v };
    const secs = sections(f);
    const sec = secs.length >= 4 ? secs[3] : secs.find((s) => s.isText);
    if (!sec) return { text: v };
    return { text: renderText(sec, v), color: sec.color };
  }
  if (!isFinite(v)) return { text: "#NUM!" };
  if (!f) return { text: formatGeneralNumber(v) };
  const secs = sections(f);
  let sec = secs[0];
  let num = v;
  if (secs.some((s) => s.cond)) {
    const match = (s: Section) => {
      const c = s.cond!;
      return c.op === "<" ? v < c.v : c.op === ">" ? v > c.v : c.op === "<=" ? v <= c.v : c.op === ">=" ? v >= c.v : c.op === "=" ? v === c.v : v !== c.v;
    };
    sec = secs.find((s) => s.cond && match(s)) ?? secs.find((s) => !s.cond && !s.isText) ?? secs[0];
    if (v < 0 && sec !== secs[0] && sec.cond) num = Math.abs(v);
  } else if (v < 0 && secs.length >= 2 && secs[1].tokens.length) {
    sec = secs[1];
    num = -v;
  } else if (v === 0 && secs.length >= 3 && secs[2].tokens.length) {
    sec = secs[2];
  }
  if (sec.isDate) {
    if (num < 0) return { text: "#".repeat(8) };
    return { text: renderDate(sec, num), color: sec.color };
  }
  if (!sec.hasNumber) {
    // A section with only text, such as "-" for zero.
    return { text: renderText(sec, String(num)), color: sec.color };
  }
  let text = renderNumber(sec, num);
  // A single section shows negatives with a minus sign.
  if (v < 0 && sec === secs[0] && !(secs.length >= 2 && secs[1].tokens.length) && /[1-9]/.test(text)) text = "-" + text;
  return { text, color: sec.color };
}

function renderText(sec: Section, s: string): string {
  return sec.tokens.map((t) => (t.k === "text" ? s : t.k === "lit" ? t.s : t.k === "date" ? t.s : "")).join("");
}

function renderDate(sec: Section, serial: number): string {
  const p = serialToParts(serial);
  const hasAmPm = sec.tokens.some((t) => t.k === "ampm");
  const fracDigits = (sec.tokens.find((t) => t.k === "date" && t.s.startsWith(".")) as { s: string } | undefined)?.s.length;
  let secs = p.s;
  if (!fracDigits && p.ms >= 500) secs += 1; // round seconds when not shown with decimals
  let out = "";
  for (const t of sec.tokens) {
    if (t.k === "lit") out += t.s;
    else if (t.k === "ampm") out += t.s.toLowerCase().startsWith("a/p") ? (p.h < 12 ? "A" : "P") : p.h < 12 ? "AM" : "PM";
    else if (t.k === "elapsed") {
      const total = serial * 24;
      const v = t.s[0] === "h" ? Math.floor(total) : t.s[0] === "m" ? Math.floor(serial * 1440) : Math.round(serial * 86400);
      out += String(v).padStart(t.s.length, "0");
    } else if (t.k === "date") {
      const s = t.s;
      switch (s[0]) {
        case "y":
          out += s.length <= 2 ? String(p.y % 100).padStart(2, "0") : String(p.y);
          break;
        case "m":
          out += s.length === 1 ? p.m : s.length === 2 ? String(p.m).padStart(2, "0") : s.length === 3 ? MONTHS[p.m - 1].slice(0, 3) : s.length === 5 ? MONTHS[p.m - 1][0] : MONTHS[p.m - 1];
          break;
        case "M":
          out += s.length === 1 ? p.min : String(p.min).padStart(2, "0");
          break;
        case "d":
          out += s.length === 1 ? p.d : s.length === 2 ? String(p.d).padStart(2, "0") : s.length === 3 ? DAYS[p.dow].slice(0, 3) : DAYS[p.dow];
          break;
        case "h": {
          let hh = p.h;
          if (hasAmPm) hh = hh % 12 || 12;
          out += s.length === 1 ? hh : String(hh).padStart(2, "0");
          break;
        }
        case "s":
          out += s.length === 1 ? Math.min(59, secs) : String(Math.min(59, secs)).padStart(2, "0");
          break;
        case ".":
          out += "." + String(Math.floor((p.ms / 1000) * 10 ** (s.length - 1))).padStart(s.length - 1, "0");
          break;
        default:
          out += s;
      }
    } else if (t.k === "digit") out += t.c === "0" ? "0" : "";
    else if (t.k === "dot") out += ".";
    else if (t.k === "comma") out += ",";
    else if (t.k === "slash") out += "/";
  }
  return out;
}

function renderNumber(sec: Section, value: number): string {
  const toks = sec.tokens;
  let v = value;
  // Percent and scaling commas.
  const pctCount = toks.filter((t) => t.k === "pct").length;
  v *= 100 ** pctCount;
  const firstDigit = toks.findIndex((t) => t.k === "digit");
  let lastDigit = -1;
  toks.forEach((t, i) => t.k === "digit" && (lastDigit = i));
  let scale = 0;
  for (let i = lastDigit + 1; i < toks.length && toks[i].k === "comma"; i++) scale++;
  // Commas right before the decimal point scale too ("#,##0,.0").
  const dotIdx = toks.findIndex((t) => t.k === "dot");
  if (dotIdx > 0) for (let i = dotIdx - 1; i >= 0 && toks[i].k === "comma"; i--) scale++;
  v /= 1000 ** scale;

  const expIdx = toks.findIndex((t) => t.k === "exp");
  const slashIdx = toks.findIndex((t) => t.k === "slash");
  if (slashIdx > 0) return renderFraction(toks, v, slashIdx);

  const intEnd = dotIdx >= 0 ? dotIdx : expIdx >= 0 ? expIdx : toks.length;
  const intToks = toks.slice(0, intEnd);
  const decToks = dotIdx >= 0 ? toks.slice(dotIdx + 1, expIdx >= 0 ? expIdx : toks.length) : [];
  const expToks = expIdx >= 0 ? toks.slice(expIdx + 1) : [];
  const decPlaces = decToks.filter((t) => t.k === "digit").length;
  const grouping = intToks.some((t, i) => t.k === "comma" && i > firstDigit && i < lastDigit && intToks.slice(i + 1).some((x) => x.k === "digit"));

  let exponent = 0;
  if (expIdx >= 0 && v !== 0) {
    const intPlaces = Math.max(1, intToks.filter((t) => t.k === "digit").length);
    exponent = Math.floor(Math.log10(Math.abs(v)));
    // Engineering style (##0.0E+0) groups exponents by the number of integer placeholders.
    exponent = intPlaces > 1 ? Math.floor(exponent / intPlaces) * intPlaces : exponent;
    v /= 10 ** exponent;
  }

  let fixed = Math.abs(v).toFixed(Math.min(20, decPlaces));
  if (fixed.includes("e")) fixed = Math.abs(v).toLocaleString("en-GB", { useGrouping: false, maximumFractionDigits: decPlaces });
  let [intDigits, decDigits = ""] = fixed.split(".");
  if (intDigits === "0") intDigits = "";

  // Integer part: fill placeholders from the right.
  let out = "";
  const intPh = intToks.filter((t) => t.k === "digit").length;
  let di = intDigits.length - 1;
  let phSeen = 0;
  let digitCount = 0;
  const pushDigit = (d: string) => {
    if (grouping && digitCount > 0 && digitCount % 3 === 0 && d !== " ") out = "," + out;
    out = d + out;
    digitCount++;
  };
  for (let i = intToks.length - 1; i >= 0; i--) {
    const t = intToks[i];
    if (t.k === "digit") {
      phSeen++;
      if (di >= 0) pushDigit(intDigits[di--]);
      else if (t.c === "0") pushDigit("0");
      else if (t.c === "?") out = " " + out;
      if (phSeen === intPh) while (di >= 0) pushDigit(intDigits[di--]);
    } else if (t.k === "lit") out = t.s + out;
    else if (t.k === "text") out = out;
    // commas and percent are handled elsewhere / below
    else if (t.k === "pct") out = "%" + out;
  }
  if (intPh === 0 && intDigits) out = intDigits + out;

  if (dotIdx >= 0) {
    let dec = "";
    let k = 0;
    const digits = decDigits.padEnd(decPlaces, "0");
    // Trailing zeros for "#" placeholders are dropped.
    const phs = decToks.filter((t) => t.k === "digit") as { c: string }[];
    let keep = digits.length;
    for (let j = phs.length - 1; j >= 0; j--) {
      if (phs[j].c === "0") break;
      if (digits[j] === "0") keep = j;
      else break;
    }
    for (const t of decToks) {
      if (t.k === "digit") {
        if (k < keep) dec += digits[k];
        else if (t.c === "?") dec += " ";
        k++;
      } else if (t.k === "lit") dec += t.s;
      else if (t.k === "pct") dec += "%";
    }
    out += "." + dec;
  }
  if (expIdx >= 0) {
    const ePh = expToks.filter((t) => t.k === "digit").length;
    const sign = exponent < 0 ? "-" : toks[expIdx].k === "exp" && (toks[expIdx] as { sign: string }).sign === "+" ? "+" : "";
    out += "E" + sign + String(Math.abs(exponent)).padStart(ePh, "0");
    for (const t of expToks) if (t.k === "lit") out += t.s;
  }
  return out;
}

function renderFraction(toks: Tok[], v: number, slashIdx: number): string {
  const denToks = toks.slice(slashIdx + 1).filter((t) => t.k === "digit");
  const fixedDen = parseInt(toks.slice(slashIdx + 1).map((t) => (t.k === "lit" ? t.s : "")).join(""), 10);
  const maxDen = fixedDen || 10 ** Math.max(1, denToks.length) - 1;
  // Is there a whole-number part (a digit group, then a space, before the numerator)?
  const before = toks.slice(0, slashIdx);
  const spaceIdx = before.findIndex((t, i) => t.k === "lit" && t.s === " " && before.slice(0, i).some((x) => x.k === "digit"));
  const hasWhole = spaceIdx > 0;
  const abs = Math.abs(v);
  const whole = hasWhole ? Math.floor(abs) : 0;
  const frac = abs - whole;
  let bestN = 0;
  let bestD = 1;
  if (fixedDen) {
    bestD = fixedDen;
    bestN = Math.round(frac * fixedDen);
  } else {
    let bestErr = Infinity;
    for (let d = 1; d <= maxDen; d++) {
      const n = Math.round(frac * d);
      const e = Math.abs(frac - n / d);
      if (e < bestErr - 1e-12) {
        bestErr = e;
        bestN = n;
        bestD = d;
      }
    }
  }
  if (bestN === bestD && hasWhole) return String(whole + 1);
  if (bestN === 0) return hasWhole ? String(whole) : "0";
  return `${hasWhole && whole ? whole + " " : ""}${bestN}/${bestD}`;
}

// ---------- typed input ----------

export interface ParsedInput {
  value: string | number | boolean | null;
  /** A number format that matches how the value was typed (only when the cell has none). */
  format?: string;
}

/** Interprets what a user typed into a cell (not formulas). */
export function parseInput(raw: string, currency = "£"): ParsedInput {
  if (raw === "") return { value: null };
  if (raw.startsWith("'")) return { value: raw.slice(1) };
  const t = raw.trim();
  const up = t.toUpperCase();
  if (up === "TRUE") return { value: true };
  if (up === "FALSE") return { value: false };
  if (/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(t)) {
    return { value: parseFloat(t), format: /e/i.test(t) ? "0.00E+00" : undefined };
  }
  // Percentages
  let m = /^([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.(\d+))?)\s*%$/.exec(t);
  if (m && /\d/.test(m[1])) {
    return { value: parseFloat(m[1].replace(/,/g, "")) / 100, format: m[2] ? `0.${"0".repeat(m[2].length)}%` : "0%" };
  }
  // Currency
  m = /^(-?)\s*([£$€¥])\s*(-?)((?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.(\d+))?)$/.exec(t);
  if (m && /\d/.test(m[4])) {
    const n = parseFloat(m[4].replace(/,/g, "")) * (m[1] || m[3] ? -1 : 1);
    const sym = m[2];
    return { value: n, format: m[5] ? `${sym}#,##0.00` : `${sym}#,##0` };
  }
  // Thousands separators
  m = /^([+-]?)(\d{1,3}(?:,\d{3})+)(\.\d+)?$/.exec(t);
  if (m) return { value: parseFloat((m[1] + m[2] + (m[3] ?? "")).replace(/,/g, "")), format: m[3] ? "#,##0.00" : "#,##0" };
  // Accounting-style negatives: (123)
  m = /^\((\d+(?:\.\d+)?)\)$/.exec(t);
  if (m) return { value: -parseFloat(m[1]) };
  // Times and dates
  const tm = parseTimeText(t);
  if (tm !== null) return { value: tm, format: /am|pm|a$|p$/i.test(t) ? "h:mm AM/PM" : /:\d{2}:\d{2}/.test(t) ? "hh:mm:ss" : "hh:mm" };
  const d = parseDateText(t);
  if (d !== null) {
    const hasTime = /\d:\d{2}/.test(t);
    const named = /[A-Za-z]{3}/.test(t);
    return { value: d, format: hasTime ? "dd/mm/yyyy hh:mm" : named ? "dd-mmm-yy" : "dd/mm/yyyy" };
  }
  void currency;
  return { value: raw };
}

/** Text to show in the formula bar / cell editor for a stored value. */
export function editText(v: string | number | boolean | null | undefined, fmt?: string): string {
  if (v === null || v === undefined) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "string") return /^[=+]/.test(v) || (/^-/.test(v) && v.length > 1) || parseInput(v).value !== v ? `'${v}` : v;
  if (isDateFormat(fmt)) {
    const p = serialToParts(v);
    const time = `${String(p.h).padStart(2, "0")}:${String(p.min).padStart(2, "0")}:${String(p.s).padStart(2, "0")}`;
    if (v < 1) return time;
    const date = `${String(p.d).padStart(2, "0")}/${String(p.m).padStart(2, "0")}/${p.y}`;
    return v % 1 ? `${date} ${time}` : date;
  }
  if (fmt && /%/.test(fmt) && !/"/.test(fmt)) return `${+(v * 100).toPrecision(15)}%`;
  return String(+v.toPrecision(15));
}

// ---------- format presets and helpers ----------

export function currencyFormat(sym: string, decimals = 2) {
  const d = decimals ? "." + "0".repeat(decimals) : "";
  return `${sym}#,##0${d};[Red]-${sym}#,##0${d}`;
}

export function accountingFormat(sym: string) {
  return `_-${sym}* #,##0.00_-;-${sym}* #,##0.00_-;_-${sym}* "-"??_-;_-@_-`;
}

export const FORMAT_PRESETS = (sym: string) => [
  { id: "general", label: "General", fmt: "General", sample: "1234.5" },
  { id: "number", label: "Number", fmt: "#,##0.00", sample: "1,234.50" },
  { id: "currency", label: "Currency", fmt: currencyFormat(sym), sample: `${sym}1,234.50` },
  { id: "accounting", label: "Accounting", fmt: accountingFormat(sym), sample: `${sym} 1,234.50` },
  { id: "shortDate", label: "Short Date", fmt: "dd/mm/yyyy", sample: "25/12/2026" },
  { id: "longDate", label: "Long Date", fmt: "dddd, d mmmm yyyy", sample: "Friday, 25 December 2026" },
  { id: "time", label: "Time", fmt: "hh:mm:ss", sample: "13:30:55" },
  { id: "percent", label: "Percentage", fmt: "0.00%", sample: "12.50%" },
  { id: "fraction", label: "Fraction", fmt: "# ?/?", sample: "1 1/2" },
  { id: "scientific", label: "Scientific", fmt: "0.00E+00", sample: "1.23E+03" },
  { id: "text", label: "Text", fmt: "@", sample: "1234.5" },
];

/** Adds or removes one decimal place from a format code. */
export function stepDecimals(fmt: string | undefined, dir: 1 | -1, value?: Value): string {
  let f = !fmt || fmt.toLowerCase() === "general" ? "" : fmt;
  if (!f) {
    let dec = 0;
    if (typeof value === "number") {
      const s = formatGeneralNumber(value);
      dec = s.includes(".") && !/E/.test(s) ? s.split(".")[1].length : 0;
    }
    f = dec ? "0." + "0".repeat(dec) : "0";
    if (dir < 0 && !dec) return "0";
  }
  return splitSections(f)
    .map((sec) => {
      if (dir > 0) {
        if (/0\.0*/.test(sec)) return sec.replace(/(0\.0*)/, "$10");
        return sec.replace(/(.*[0#])(?![^"]*")/, "$1.0");
      }
      return sec.replace(/0\.(0*)0/, (_m, rest: string) => (rest.length ? `0.${rest}` : "0"));
    })
    .join(";");
}
