// Excel stores newer functions and spilling references in its files with prefixes that it never shows.
// This turns formulas from the app into that form and back.
import { refText, tokenize, type Token } from "../engine/parser";
import type { Range } from "../engine/address";

// Functions added since Excel 2007, stored as "_xlfn.NAME".
const NEWER = new Set((
  "ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW " +
  "CEILING.MATH CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH " +
  "COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FLOOR.MATH FORECAST.LINEAR FORMULATEXT " +
  "GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP " +
  "MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTOF " +
  "PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST " +
  "RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT " +
  "TOCOL TOROW TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST"
).split(" "));

/** Names given to values inside LET and LAMBDA. */
function localNames(toks: Token[]): Set<string> {
  const out = new Set<string>();
  const real = toks.filter((t) => t.type !== "ws");
  const open: { fn: string; arg: number }[] = [];
  real.forEach((t, i) => {
    const top = open[open.length - 1];
    if (t.type === "(") open.push({ fn: real[i - 1]?.type === "func" ? String(real[i - 1].value) : "", arg: 0 });
    else if (t.type === ")") open.pop();
    else if (t.type === "," && top) top.arg++;
    else if (t.type === "name" && top && (real[i - 1].type === "(" || real[i - 1].type === ",") && real[i + 1]?.type === ",") {
      if (top.fn === "LAMBDA" || (top.fn === "LET" && top.arg % 2 === 0)) out.add(t.text.toLowerCase());
    }
  });
  return out;
}

/** Where the value that starts at token i ends (for "@"). */
function operandEnd(toks: Token[], i: number): number {
  while (toks[i]?.type === "ws") i++;
  if (toks[i]?.type === "func") {
    i++;
    while (toks[i]?.type === "ws") i++;
  }
  if (toks[i]?.type !== "(") return i;
  let depth = 0;
  for (; i < toks.length; i++) {
    if (toks[i].type === "(") depth++;
    else if (toks[i].type === ")" && --depth === 0) return i;
  }
  return toks.length - 1;
}

export function toExcel(formula: string): string {
  let toks: Token[];
  try {
    toks = tokenize(formula);
  } catch {
    return formula;
  }
  const locals = localNames(toks);
  const write = (from: number, to: number): string => {
    let out = "";
    for (let i = from; i <= to; i++) {
      const t = toks[i];
      if (t.type === "op" && t.text === "@") {
        const end = operandEnd(toks, i + 1);
        out += `_xlfn.SINGLE(${write(i + 1, end)})`;
        i = end;
      } else if (t.type === "ref" && t.ref!.spill) out += `_xlfn.ANCHORARRAY(${refText({ ...t.ref!, spill: undefined })})`;
      else if ((t.type === "name" || t.type === "func") && locals.has(t.text.toLowerCase())) out += `_xlpm.${t.text}`;
      else if (t.type === "func") {
        const name = String(t.value);
        out += name === "FILTER" || name === "SORT" ? `_xlfn._xlws.${name}` : NEWER.has(name) ? `_xlfn.${name}` : t.text;
      } else out += t.text;
    }
    return out;
  };
  return write(0, toks.length - 1);
}

/** Applies fn to the parts of a formula outside quotes. */
function outsideQuotes(f: string, fn: (part: string) => string): string {
  return f.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/).map((p, i) => (i % 2 ? p : fn(p))).join("");
}

export function fromExcel(f: string): string {
  let out = f;
  if (/_xl/i.test(f)) {
    out = outsideQuotes(f, (p) => p.replace(/_xlfn\.|_xlws\.|_xlpm\./gi, ""));
    // The cell inside is a plain reference, so a simple pattern is enough, quoted sheet names included.
    out = out.replace(/\bANCHORARRAY\(((?:'(?:[^']|'')+'!|[^()'!,]+!)?\$?[A-Z]{1,3}\$?\d+)\)/gi, "$1#");
    for (let at = out.search(/\bSINGLE\(/i); at >= 0; at = out.search(/\bSINGLE\(/i)) {
      let depth = 0, end = at + 6, quoted = "";
      for (; end < out.length; end++) {
        const ch = out[end];
        if (quoted) quoted = ch === quoted ? "" : quoted;
        else if (ch === '"' || ch === "'") quoted = ch;
        else if (ch === "(") depth++;
        else if (ch === ")" && --depth === 0) break;
      }
      const inner = out.slice(at + 7, end);
      out = `${out.slice(0, at)}@${/^[^\s+\-*/^&=<>,]+$/.test(inner) || /^[A-Z0-9.]+\([^()]*\)$/i.test(inner) ? inner : `(${inner})`}${out.slice(end + 1)}`;
    }
  }
  return out;
}

// ---------- tables ----------

export interface ExcelTable {
  name: string;
  sheet: string;
  range: Range;
  columns: string[];
  headerRows: number;
  totalRows: number;
}

/**
 * Replaces references to Excel tables ("Sales[Amount]", "[@Amount]") with ordinary ranges. The app has no
 * tables of its own, so without this those formulas would only give errors.
 */
export function withoutTables(formula: string, tables: ExcelTable[], at?: { sheet: string; row: number; col: number }): string {
  if (!tables.length || !formula.includes("[") && !tables.some((t) => formula.toLowerCase().includes(t.name.toLowerCase()))) return formula;
  const own = at && tables.find((t) => t.sheet === at.sheet && at.row >= t.range.r1 && at.row <= t.range.r2 && at.col >= t.range.c1 && at.col <= t.range.c2);
  const plain = (s: string) => s.replace(/'(.)/g, "$1").trim().toLowerCase();

  const resolve = (t: ExcelTable, spec: string | null): string | null => {
    const body = { r1: t.range.r1 + t.headerRows, r2: t.range.r2 - t.totalRows };
    let { r1, r2 } = body;
    let c1 = t.range.c1, c2 = t.range.c2;
    let thisRow = false;
    if (spec) {
      let rest = spec.trim();
      if (rest.startsWith("@")) {
        thisRow = true;
        rest = rest.slice(1).trim();
      }
      const parts = rest.startsWith("[") ? [...rest.matchAll(/\[((?:'.|[^\]'])*)\]|([^[\],:\s][^[\],:]*)/g)].map((m) => m[1] ?? m[2]) : rest ? [rest] : [];
      const cols: number[] = [];
      const items: string[] = [];
      for (const p of parts) {
        if (p.startsWith("#")) items.push(p.toLowerCase());
        else {
          const i = t.columns.findIndex((c) => c.toLowerCase() === plain(p));
          if (i < 0) return null;
          cols.push(i);
        }
      }
      if (cols.length) {
        c1 = t.range.c1 + Math.min(...cols);
        c2 = t.range.c1 + Math.max(...cols);
      }
      if (items.length) {
        const rows = items.flatMap((x) => (x === "#all" ? [t.range.r1, t.range.r2] : x === "#headers" ? [t.range.r1] : x === "#totals" ? [t.range.r2] : x === "#data" ? [body.r1, body.r2] : []));
        if (items.includes("#this row")) thisRow = true;
        else if (rows.length) {
          r1 = Math.min(...rows);
          r2 = Math.max(...rows);
        }
      }
    }
    if (thisRow) {
      if (!at) return null;
      r1 = r2 = at.row;
    }
    const kind = r1 === r2 && c1 === c2 ? "cell" : "range";
    const abs = !thisRow;
    return refText({ sheet: at?.sheet === t.sheet ? undefined : t.sheet, kind, r1, c1, r2, c2, ar1: abs, ar2: abs, ac1: true, ac2: true });
  };

  // Text and sheet names stay as they are; everything else is scanned for "Name[...]", "[...]" and "Name".
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || (ch === "'" && !/\w$/.test(out))) {
      let j = i + 1;
      while (j < formula.length && !(formula[j] === ch && formula[j + 1] !== ch)) j += formula[j] === ch ? 2 : 1;
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    const word = /^[A-Za-z_\\\u00c0-\uffff][\w.\\\u00c0-\uffff]*/.exec(formula.slice(i))?.[0] ?? "";
    const end = i + word.length;
    const t = word ? tables.find((x) => x.name.toLowerCase() === word.toLowerCase()) : own;
    if (t && formula[end] === "[") {
      let depth = 0, j = end;
      for (; j < formula.length; j++) {
        if (formula[j] === "'") j++;
        else if (formula[j] === "[") depth++;
        else if (formula[j] === "]" && --depth === 0) break;
      }
      const text = resolve(t, formula.slice(end + 1, j));
      out += text ?? formula.slice(i, j + 1);
      i = j + 1;
    } else if (t && word && formula[end] !== "(" && formula[end] !== "!") {
      out += resolve(t, null);
      i = end;
    } else {
      out += word || ch;
      i = end + (word ? 0 : 1);
    }
  }
  return out;
}
