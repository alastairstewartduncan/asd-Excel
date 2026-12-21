// Formula tokenizer, parser and reference rewriting (for fill, copy, insert and delete).
import { colIndex, colName, MAX_COLS, MAX_ROWS, quoteSheet } from "./address";
import { ERRORS, type ErrorCode, type Result } from "./values";

// ---------- tokens ----------

export type TokType = "num" | "str" | "bool" | "err" | "ref" | "name" | "func" | "op" | "(" | ")" | "," | ";" | "{" | "}" | "ws";

export interface RefInfo {
  sheet?: string;
  kind: "cell" | "range" | "cols" | "rows";
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  /** Absolute ($) flags for each part. */
  ar1: boolean;
  ac1: boolean;
  ar2: boolean;
  ac2: boolean;
  /** "A1#": the whole result that spills from the cell. */
  spill?: boolean;
}

export interface Token {
  type: TokType;
  text: string;
  start: number;
  end: number;
  ref?: RefInfo;
  value?: number | string | boolean;
}

const CELL = String.raw`(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})`;
const RE_RANGE = new RegExp(`^${CELL}:${CELL}`);
const RE_CELL = new RegExp(`^${CELL}(?![A-Za-z0-9_.(])`);
const RE_COLS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(])/;
const RE_ROWS = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![0-9.])/;
const RE_NUM = /^(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?/;
const RE_NAME = /^[A-Za-z_\\][A-Za-z0-9_.\\]*/;
const RE_SHEET_PLAIN = /^([A-Za-z_][A-Za-z0-9_.]*)!/;
const RE_SHEET_QUOTED = /^'((?:[^']|'')+)'!/;

export class FormulaError extends Error {}

function validCell(col: string, row: string) {
  const c = colIndex(col);
  const r = parseInt(row, 10) - 1;
  return c >= 0 && c < MAX_COLS && r >= 0 && r < MAX_ROWS;
}

/** Splits a formula (without the leading "=") into tokens. Whitespace is kept so text can be rebuilt. */
export function tokenize(src: string): Token[] {
  const out: Token[] = [];
  let i = 0;
  while (i < src.length) {
    const rest = src.slice(i);
    const ch = src[i];
    let m: RegExpExecArray | null;

    if (/\s/.test(ch)) {
      let j = i;
      while (j < src.length && /\s/.test(src[j])) j++;
      out.push({ type: "ws", text: src.slice(i, j), start: i, end: j });
      i = j;
      continue;
    }
    if (ch === '"') {
      let j = i + 1;
      let s = "";
      for (;;) {
        if (j >= src.length) throw new FormulaError("A text value is missing its closing quote.");
        if (src[j] === '"') {
          if (src[j + 1] === '"') {
            s += '"';
            j += 2;
            continue;
          }
          break;
        }
        s += src[j++];
      }
      out.push({ type: "str", text: src.slice(i, j + 1), start: i, end: j + 1, value: s });
      i = j + 1;
      continue;
    }
    if (ch === "#") {
      const e = ERRORS.find((code) => rest.toUpperCase().startsWith(code));
      if (e) {
        out.push({ type: "err", text: e, start: i, end: i + e.length, value: e });
        i += e.length;
        continue;
      }
      throw new FormulaError(`Unknown error value ${rest.slice(0, 8)}`);
    }

    // Sheet prefix, then a reference.
    let sheet: string | undefined;
    let prefixLen = 0;
    if ((m = RE_SHEET_QUOTED.exec(rest))) {
      sheet = m[1].replace(/''/g, "'");
      prefixLen = m[0].length;
    } else if ((m = RE_SHEET_PLAIN.exec(rest))) {
      sheet = m[1];
      prefixLen = m[0].length;
    }
    const body = rest.slice(prefixLen);
    const ref = matchRef(body);
    if (ref) {
      ref.info.sheet = sheet;
      let len = prefixLen + ref.len;
      if (ref.info.kind === "cell" && src[i + len] === "#") {
        ref.info.spill = true;
        len++;
      }
      out.push({ type: "ref", text: src.slice(i, i + len), start: i, end: i + len, ref: ref.info });
      i += len;
      continue;
    }
    if (sheet !== undefined) {
      if (/^#REF!/i.test(body)) {
        const len = prefixLen + 5;
        out.push({ type: "err", text: src.slice(i, i + len), start: i, end: i + len, value: "#REF!" });
        i += len;
        continue;
      }
      throw new FormulaError(`Expected a cell reference after ${sheet}!`);
    }

    if ((m = RE_NUM.exec(rest))) {
      out.push({ type: "num", text: m[0], start: i, end: i + m[0].length, value: parseFloat(m[0]) });
      i += m[0].length;
      continue;
    }
    if ((m = RE_NAME.exec(rest))) {
      const word = m[0];
      const after = src.slice(i + word.length).trimStart();
      const up = word.toUpperCase();
      if (after.startsWith("(")) out.push({ type: "func", text: word, start: i, end: i + word.length, value: up });
      else if (up === "TRUE" || up === "FALSE") out.push({ type: "bool", text: word, start: i, end: i + word.length, value: up === "TRUE" });
      else out.push({ type: "name", text: word, start: i, end: i + word.length, value: word });
      i += word.length;
      continue;
    }
    const two = src.slice(i, i + 2);
    if (two === "<=" || two === ">=" || two === "<>") {
      out.push({ type: "op", text: two, start: i, end: i + 2 });
      i += 2;
      continue;
    }
    if ("+-*/^&=<>%@".includes(ch)) {
      out.push({ type: "op", text: ch, start: i, end: i + 1 });
      i++;
      continue;
    }
    if ("(),;{}".includes(ch)) {
      out.push({ type: ch as TokType, text: ch, start: i, end: i + 1 });
      i++;
      continue;
    }
    throw new FormulaError(`Unexpected character "${ch}"`);
  }
  return out;
}

function matchRef(s: string): { info: RefInfo; len: number } | null {
  let m: RegExpExecArray | null;
  if ((m = RE_RANGE.exec(s)) && validCell(m[2], m[4]) && validCell(m[6], m[8]) && !/^[A-Za-z0-9_.(]/.test(s.slice(m[0].length))) {
    return {
      len: m[0].length,
      info: {
        kind: "range",
        c1: colIndex(m[2]), r1: +m[4] - 1, c2: colIndex(m[6]), r2: +m[8] - 1,
        ac1: !!m[1], ar1: !!m[3], ac2: !!m[5], ar2: !!m[7],
      },
    };
  }
  if ((m = RE_CELL.exec(s)) && validCell(m[2], m[4])) {
    const c = colIndex(m[2]);
    const r = +m[4] - 1;
    return { len: m[0].length, info: { kind: "cell", c1: c, r1: r, c2: c, r2: r, ac1: !!m[1], ar1: !!m[3], ac2: !!m[1], ar2: !!m[3] } };
  }
  if ((m = RE_COLS.exec(s))) {
    const c1 = colIndex(m[2]);
    const c2 = colIndex(m[4]);
    if (c1 < MAX_COLS && c2 < MAX_COLS) {
      return { len: m[0].length, info: { kind: "cols", c1, c2, r1: 0, r2: MAX_ROWS - 1, ac1: !!m[1], ac2: !!m[3], ar1: true, ar2: true } };
    }
  }
  if ((m = RE_ROWS.exec(s))) {
    const r1 = +m[2] - 1;
    const r2 = +m[4] - 1;
    if (r1 >= 0 && r2 >= 0 && r1 < MAX_ROWS && r2 < MAX_ROWS) {
      return { len: m[0].length, info: { kind: "rows", r1, r2, c1: 0, c2: MAX_COLS - 1, ar1: !!m[1], ar2: !!m[3], ac1: true, ac2: true } };
    }
  }
  return null;
}

export function refText(r: RefInfo): string {
  const pre = r.sheet !== undefined ? `${quoteSheet(r.sheet)}!` : "";
  const cell = (row: number, col: number, ar: boolean, ac: boolean) => `${ac ? "$" : ""}${colName(col)}${ar ? "$" : ""}${row + 1}`;
  switch (r.kind) {
    case "cell":
      return pre + cell(r.r1, r.c1, r.ar1, r.ac1) + (r.spill ? "#" : "");
    case "range":
      return pre + cell(r.r1, r.c1, r.ar1, r.ac1) + ":" + cell(r.r2, r.c2, r.ar2, r.ac2);
    case "cols":
      return `${pre}${r.ac1 ? "$" : ""}${colName(r.c1)}:${r.ac2 ? "$" : ""}${colName(r.c2)}`;
    case "rows":
      return `${pre}${r.ar1 ? "$" : ""}${r.r1 + 1}:${r.ar2 ? "$" : ""}${r.r2 + 1}`;
  }
}

/**
 * Rewrites every reference in a formula. fn returns the new reference, or null for #REF!.
 * The formula is given and returned without its leading "=".
 */
export function transformRefs(formula: string, fn: (r: RefInfo) => RefInfo | null): string {
  let toks: Token[];
  try {
    toks = tokenize(formula);
  } catch {
    return formula;
  }
  let out = "";
  for (const t of toks) {
    if (t.type === "ref" && t.ref) {
      const next = fn({ ...t.ref });
      out += next ? refText(next) : (t.ref.sheet !== undefined ? `${quoteSheet(t.ref.sheet)}!` : "") + "#REF!";
    } else out += t.text;
  }
  return out;
}

/** Moves relative references by (dr, dc), as when a formula is copied or filled. */
export function offsetFormula(formula: string, dr: number, dc: number): string {
  if (!dr && !dc) return formula;
  return transformRefs(formula, (r) => {
    if (r.kind !== "cols") {
      if (!r.ar1) r.r1 += dr;
      if (!r.ar2) r.r2 += dr;
    }
    if (r.kind !== "rows") {
      if (!r.ac1) r.c1 += dc;
      if (!r.ac2) r.c2 += dc;
    }
    if (r.r1 < 0 || r.r2 < 0 || r.c1 < 0 || r.c2 < 0 || r.r1 >= MAX_ROWS || r.r2 >= MAX_ROWS || r.c1 >= MAX_COLS || r.c2 >= MAX_COLS) return null;
    return r;
  });
}

/** Lists the references a formula uses (for highlighting them while editing). */
export function formulaRefs(formula: string): { ref: RefInfo; start: number; end: number }[] {
  try {
    return tokenize(formula)
      .filter((t) => t.type === "ref")
      .map((t) => ({ ref: t.ref!, start: t.start, end: t.end }));
  } catch {
    return [];
  }
}

// ---------- syntax tree ----------

export type Node =
  | { t: "num"; v: number }
  | { t: "str"; v: string }
  | { t: "bool"; v: boolean }
  | { t: "err"; v: ErrorCode }
  | { t: "ref"; ref: RefInfo }
  | { t: "name"; name: string }
  | { t: "fn"; name: string; args: Node[] }
  | { t: "un"; op: string; a: Node }
  | { t: "bin"; op: string; a: Node; b: Node }
  | { t: "pct"; a: Node }
  | { t: "arr"; rows: Node[][] }
  /** Calls the result of an expression, e.g. LAMBDA(x, x+1)(2). */
  | { t: "call"; fn: Node; args: Node[] }
  /** "@": the single value on the formula's own row or column. */
  | { t: "one"; a: Node }
  /** A value worked out already (used when functions call each other). */
  | { t: "val"; v: Result }
  | { t: "empty" };

const BIN_PREC: Record<string, number> = { "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5 };

const cache = new Map<string, Node>();

export function parseFormula(formula: string): Node {
  const hit = cache.get(formula);
  if (hit) return hit;
  const toks = tokenize(formula).filter((t) => t.type !== "ws");
  let p = 0;
  const peek = () => toks[p];
  const next = () => toks[p++];
  const expect = (type: TokType) => {
    const t = next();
    if (!t || t.type !== type) throw new FormulaError(t ? `Unexpected "${t.text}"` : `Missing "${type}"`);
    return t;
  };

  const parseExpr = (minPrec: number): Node => {
    let left = parseUnary();
    for (;;) {
      const t = peek();
      if (!t || t.type !== "op") break;
      if (t.text === "%") {
        next();
        left = { t: "pct", a: left };
        continue;
      }
      const prec = BIN_PREC[t.text];
      if (prec === undefined || prec < minPrec) break;
      next();
      // ^ is left-associative in Excel too.
      const right = parseExpr(prec + 1);
      left = { t: "bin", op: t.text, a: left, b: right };
    }
    return left;
  };

  const parseUnary = (): Node => {
    const t = peek();
    if (t && t.type === "op" && (t.text === "-" || t.text === "+")) {
      next();
      const a = parseUnary();
      return t.text === "-" ? { t: "un", op: "-", a } : a;
    }
    if (t && t.type === "op" && t.text === "@") {
      next();
      return { t: "one", a: parseUnary() };
    }
    let node = parsePrimary();
    while (peek()?.type === "(") {
      next();
      node = { t: "call", fn: node, args: parseArgs("(") };
    }
    while (peek()?.type === "op" && peek()!.text === "%") {
      next();
      node = { t: "pct", a: node };
    }
    return node;
  };

  /** The arguments of a call, after its opening bracket. */
  const parseArgs = (label: string): Node[] => {
    const args: Node[] = [];
    if (peek()?.type === ")") {
      next();
      return args;
    }
    for (;;) {
      const n = peek();
      if (n && (n.type === "," || n.type === ")")) args.push({ t: "empty" });
      else args.push(parseExpr(0));
      const s = next();
      if (!s) throw new FormulaError(`Missing ) after ${label}`);
      if (s.type === ")") break;
      if (s.type !== ",") throw new FormulaError(`Unexpected "${s.text}"`);
    }
    return args;
  };

  const parsePrimary = (): Node => {
    const t = next();
    if (!t) throw new FormulaError("The formula is incomplete.");
    switch (t.type) {
      case "num":
        return { t: "num", v: t.value as number };
      case "str":
        return { t: "str", v: t.value as string };
      case "bool":
        return { t: "bool", v: t.value as boolean };
      case "err":
        return { t: "err", v: t.value as ErrorCode };
      case "ref":
        return { t: "ref", ref: t.ref! };
      case "name":
        return { t: "name", name: t.value as string };
      case "(": {
        const e = parseExpr(0);
        expect(")");
        return e;
      }
      case "{": {
        const rows: Node[][] = [[]];
        for (;;) {
          rows[rows.length - 1].push(parseUnary());
          const s = next();
          if (!s) throw new FormulaError("Missing }");
          if (s.type === "}") break;
          if (s.type === ";") rows.push([]);
          else if (s.type !== ",") throw new FormulaError(`Unexpected "${s.text}" in an array`);
        }
        return { t: "arr", rows };
      }
      case "func": {
        expect("(");
        return { t: "fn", name: t.value as string, args: parseArgs(`${t.text}(`) };
      }
      default:
        throw new FormulaError(`Unexpected "${t.text}"`);
    }
  };

  const node = parseExpr(0);
  if (p < toks.length) throw new FormulaError(`Unexpected "${toks[p].text}"`);
  if (cache.size > 20000) cache.clear();
  cache.set(formula, node);
  return node;
}
