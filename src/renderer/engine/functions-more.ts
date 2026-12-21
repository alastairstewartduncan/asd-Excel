// More worksheet functions: statistics, engineering, finance, databases, regular expressions and information.
import { argOf, refOf, type Arg } from "./evaluator";
import { FUNCTIONS, bool, chk, criteria, dateArg, def, holidays, int, matrix, math, mean, num, numbers, pairs, str, sum, val, variance, wrap } from "./functions";
import { Matrix, err, isErr, scalar, serialToParts, toText, type Value } from "./values";

const has = (a: Arg | undefined): a is Arg => !!a && a.node.t !== "empty";

// ---------- maths ----------

math("Math", "SINH", "SINH(number)", "Hyperbolic sine.", Math.sinh);
math("Math", "COSH", "COSH(number)", "Hyperbolic cosine.", Math.cosh);
math("Math", "TANH", "TANH(number)", "Hyperbolic tangent.", Math.tanh);
math("Math", "SQRTPI", "SQRTPI(number)", "Square root of a number times π.", (x) => Math.sqrt(x * Math.PI));
math("Math", "PERMUT", "PERMUT(number, chosen)", "Number of ordered arrangements.", (n, k) => { n = Math.floor(n); k = Math.floor(k); if (k < 0 || n < k) return NaN; let r = 1; for (let i = 0; i < k; i++) r *= n - i; return r; });
math("Math", "COMBINA", "COMBINA(number, chosen)", "Number of combinations with repeats.", (n, k) => { let r = 1; for (let i = 1; i <= k; i++) r = (r * (n + i - 1)) / i; return n < 0 || k < 0 ? NaN : Math.round(r); });
def("Math", "SUMSQ", "SUMSQ(number1, …)", "Adds the squares of numbers.", wrap((a) => sum(numbers(a).map((x) => x * x))));
for (const [name, help, fn] of [
  ["SUMXMY2", "Adds the squares of the differences between two lists.", (x: number, y: number) => (x - y) ** 2],
  ["SUMX2MY2", "Adds the differences of the squares of two lists.", (x: number, y: number) => x * x - y * y],
  ["SUMX2PY2", "Adds the sums of the squares of two lists.", (x: number, y: number) => x * x + y * y],
] as const) def("Math", name, `${name}(array_x, array_y)`, help, wrap((a) => { const [xs, ys] = pairs(a[0], a[1]); return sum(xs.map((x, i) => fn(x, ys[i]))); }));

const DIGITS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
def("Math", "BASE", "BASE(number, radix, [min_length])", "A number written in another base.", wrap((a) => {
  const n = int(a[0]), b = int(a[1]);
  return n < 0 || b < 2 || b > 36 ? err("#NUM!") : n.toString(b).toUpperCase().padStart(int(a[2], 0), "0");
}));
function fromBase(text: string, base: number): number {
  let n = 0;
  for (const ch of text.trim().toUpperCase()) {
    const d = DIGITS.indexOf(ch);
    if (d < 0 || d >= base) throw err("#NUM!");
    n = n * base + d;
  }
  return n;
}
def("Math", "DECIMAL", "DECIMAL(text, radix)", "A number from its text in another base.", wrap((a) => fromBase(str(a[0]), int(a[1]))));
const ROMANS: [string, number][] = [["M", 1000], ["CM", 900], ["D", 500], ["CD", 400], ["C", 100], ["XC", 90], ["L", 50], ["XL", 40], ["X", 10], ["IX", 9], ["V", 5], ["IV", 4], ["I", 1]];
def("Math", "ROMAN", "ROMAN(number)", "A number in Roman numerals.", wrap((a) => {
  let n = int(a[0]);
  if (n < 0 || n > 3999) return err("#VALUE!");
  let out = "";
  for (const [r, v] of ROMANS) while (n >= v) { out += r; n -= v; }
  return out;
}));
def("Math", "ARABIC", "ARABIC(text)", "A number from Roman numerals.", wrap((a) => {
  let s = str(a[0]).trim().toUpperCase();
  let n = 0;
  for (const [r, v] of ROMANS) while (s.startsWith(r)) { n += v; s = s.slice(r.length); }
  return s ? err("#VALUE!") : n;
}));

// ---------- statistics ----------

def("Statistical", "GEOMEAN", "GEOMEAN(number1, …)", "Geometric mean.", wrap((a) => { const xs = numbers(a); return !xs.length || xs.some((x) => x <= 0) ? err("#NUM!") : Math.exp(mean(xs.map(Math.log))); }));
def("Statistical", "HARMEAN", "HARMEAN(number1, …)", "Harmonic mean.", wrap((a) => { const xs = numbers(a); return !xs.length || xs.some((x) => x <= 0) ? err("#NUM!") : xs.length / sum(xs.map((x) => 1 / x)); }));
def("Statistical", "TRIMMEAN", "TRIMMEAN(array, percent)", "Mean without the highest and lowest values.", wrap((a) => {
  const xs = numbers([a[0]]).sort((x, y) => x - y);
  const p = num(a[1]);
  if (p < 0 || p >= 1 || !xs.length) return err("#NUM!");
  const k = Math.floor((xs.length * p) / 2);
  return mean(xs.slice(k, xs.length - k));
}));
def("Statistical", "AVEDEV", "AVEDEV(number1, …)", "Average distance from the mean.", wrap((a) => { const xs = numbers(a); const m = mean(xs); return xs.length ? mean(xs.map((x) => Math.abs(x - m))) : err("#NUM!"); }));
def("Statistical", "DEVSQ", "DEVSQ(number1, …)", "Sum of squared distances from the mean.", wrap((a) => { const xs = numbers(a); const m = mean(xs); return sum(xs.map((x) => (x - m) ** 2)); }));
def("Statistical", "SKEW", "SKEW(number1, …)", "How lopsided a distribution is.", wrap((a) => {
  const xs = numbers(a), n = xs.length;
  if (n < 3) return err("#DIV/0!");
  const m = mean(xs), s = Math.sqrt(variance(xs, true));
  return s ? (n / ((n - 1) * (n - 2))) * sum(xs.map((x) => ((x - m) / s) ** 3)) : err("#DIV/0!");
}));
def("Statistical", "KURT", "KURT(number1, …)", "How peaked a distribution is.", wrap((a) => {
  const xs = numbers(a), n = xs.length;
  if (n < 4) return err("#DIV/0!");
  const m = mean(xs), s = Math.sqrt(variance(xs, true));
  return s ? ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * sum(xs.map((x) => ((x - m) / s) ** 4)) - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3)) : err("#DIV/0!");
}));
for (const [name, sample] of [["COVARIANCE.S", true], ["COVARIANCE.P", false]] as const) def("Statistical", name, `${name}(array1, array2)`, `Covariance of a ${sample ? "sample" : "population"}.`, wrap((a) => {
  const [xs, ys] = pairs(a[0], a[1]);
  const mx = mean(xs), my = mean(ys);
  return sum(xs.map((x, i) => (x - mx) * (ys[i] - my))) / (xs.length - (sample ? 1 : 0));
}));
FUNCTIONS.PEARSON = FUNCTIONS.CORREL;
def("Statistical", "RSQ", "RSQ(known_ys, known_xs)", "How well a straight line fits (0 to 1).", wrap((a, ctx) => { const r = FUNCTIONS.CORREL(a, ctx); return isErr(r) ? r : (r as number) ** 2; }));
def("Statistical", "STEYX", "STEYX(known_ys, known_xs)", "Standard error of the trend line.", wrap((a, ctx) => {
  const [ys, xs] = pairs(a[0], a[1]);
  if (xs.length < 3) return err("#DIV/0!");
  const m = FUNCTIONS.SLOPE(a, ctx), b = FUNCTIONS.INTERCEPT(a, ctx);
  if (isErr(m)) return m;
  return Math.sqrt(sum(xs.map((x, i) => (ys[i] - (b as number) - (m as number) * x) ** 2)) / (xs.length - 2));
}));
def("Statistical", "TREND", "TREND(known_ys, [known_xs], [new_xs])", "Values along the straight trend line.", wrap((a) => trend(a, false)));
def("Statistical", "GROWTH", "GROWTH(known_ys, [known_xs], [new_xs])", "Values along an exponential trend.", wrap((a) => trend(a, true)));
function trend(a: Arg[], exp: boolean) {
  const my = matrix(a[0]);
  const ys = numbers([a[0]]).map((y) => (exp ? Math.log(y) : y));
  const xs = has(a[1]) ? numbers([a[1]]) : ys.map((_, i) => i + 1);
  if (xs.length !== ys.length) return err("#REF!");
  const mx = mean(xs), m0 = mean(ys);
  const sxx = sum(xs.map((x) => (x - mx) ** 2));
  const m = sxx ? sum(xs.map((x, i) => (x - mx) * (ys[i] - m0))) / sxx : 0;
  const at = (x: Value): Value => (typeof x === "number" ? (exp ? Math.exp(m0 + m * (x - mx)) : m0 + m * (x - mx)) : err("#VALUE!"));
  const want = has(a[2]) ? matrix(a[2]) : has(a[1]) ? matrix(a[1]) : new Matrix(my.rows.map((r, i) => r.map((_, j) => i * my.width + j + 1)));
  return new Matrix(want.rows.map((r) => r.map(at)));
}
def("Statistical", "LINEST", "LINEST(known_ys, [known_xs])", "The slope and intercept of the trend line.", wrap((a) => {
  const ys = numbers([a[0]]), xs = has(a[1]) ? numbers([a[1]]) : ys.map((_, i) => i + 1);
  if (xs.length !== ys.length) return err("#REF!");
  const mx = mean(xs), my = mean(ys), sxx = sum(xs.map((x) => (x - mx) ** 2));
  const m = sxx ? sum(xs.map((x, i) => (x - mx) * (ys[i] - my))) / sxx : 0;
  return new Matrix([[m, my - m * mx]]);
}));
def("Statistical", "FREQUENCY", "FREQUENCY(data, bins)", "How many values fall into each band.", wrap((a) => {
  const xs = numbers([a[0]]), bins = numbers([a[1]]);
  const sorted = [...bins].sort((x, y) => x - y);
  const count = (lo: number, hi: number) => xs.filter((x) => x > lo && x <= hi).length;
  return new Matrix([...bins.map((b) => { const i = sorted.indexOf(b); return [count(i ? sorted[i - 1] : -Infinity, b)]; }), [xs.filter((x) => x > (sorted[sorted.length - 1] ?? -Infinity)).length]]);
}));
def("Statistical", "MODE.MULT", "MODE.MULT(number1, …)", "All the most common numbers.", wrap((a) => {
  const counts = new Map<number, number>();
  for (const x of numbers(a)) counts.set(x, (counts.get(x) ?? 0) + 1);
  const best = [...counts.values()].reduce((x, y) => Math.max(x, y), 0);
  return best < 2 ? err("#N/A") : new Matrix([...counts].filter(([, n]) => n === best).map(([x]) => [x]));
}));
def("Statistical", "RANK.AVG", "RANK.AVG(number, ref, [order])", "Rank in a list, sharing the average rank between ties.", wrap((a) => {
  const x = num(a[0]), xs = numbers([a[1]]), asc = bool(a[2]);
  const ties = xs.filter((y) => y === x).length;
  return ties ? xs.filter((y) => (asc ? y < x : y > x)).length + (ties + 1) / 2 : err("#N/A");
}));
def("Statistical", "PERCENTRANK", "PERCENTRANK(array, x)", "Where a value ranks in a list, from 0 to 1.", wrap((a) => {
  const xs = numbers([a[0]]).sort((p, q) => p - q), x = num(a[1]);
  if (!xs.length || x < xs[0] || x > xs[xs.length - 1]) return err("#N/A");
  const i = xs.findIndex((y) => y >= x);
  const pos = xs[i] === x ? i : i - 1 + (x - xs[i - 1]) / (xs[i] - xs[i - 1]);
  return Math.floor((pos / (xs.length - 1)) * 1000 + 1e-9) / 1000;
}));
FUNCTIONS["PERCENTRANK.INC"] = FUNCTIONS.PERCENTRANK;

/** The standard normal distribution, by a continued fraction in the tails and a series in the middle. */
function phi(z: number): number {
  const x = Math.abs(z);
  let tail: number;
  if (x > 38) tail = 0;
  else if (x > 3) {
    let f = x;
    for (let k = 60; k >= 1; k--) f = x + k / f;
    tail = Math.exp((-x * x) / 2) / (f * Math.sqrt(2 * Math.PI));
  } else {
    let term = x, total = x;
    for (let k = 1; k < 100 && Math.abs(term) > 1e-17; k++) { term *= (x * x) / (2 * k + 1); total += term; }
    tail = 0.5 - (total * Math.exp((-x * x) / 2)) / Math.sqrt(2 * Math.PI);
  }
  return z > 0 ? 1 - tail : tail;
}
const density = (z: number) => Math.exp((-z * z) / 2) / Math.sqrt(2 * Math.PI);
function phiInv(p: number): number {
  if (p <= 0 || p >= 1) throw err("#NUM!");
  let lo = -39, hi = 39;
  for (let i = 0; i < 200; i++) { const mid = (lo + hi) / 2; if (phi(mid) < p) lo = mid; else hi = mid; }
  return (lo + hi) / 2;
}
def("Statistical", "NORM.DIST", "NORM.DIST(x, mean, standard_dev, cumulative)", "The normal distribution.", wrap((a) => {
  const s = num(a[2]);
  if (s <= 0) return err("#NUM!");
  const z = (num(a[0]) - num(a[1])) / s;
  return bool(a[3], true) ? phi(z) : density(z) / s;
}));
def("Statistical", "NORM.INV", "NORM.INV(probability, mean, standard_dev)", "The value at a point of the normal distribution.", wrap((a) => num(a[1]) + num(a[2]) * phiInv(num(a[0]))));
def("Statistical", "NORM.S.DIST", "NORM.S.DIST(z, cumulative)", "The standard normal distribution.", wrap((a) => (bool(a[1], true) ? phi(num(a[0])) : density(num(a[0])))));
def("Statistical", "NORM.S.INV", "NORM.S.INV(probability)", "The value at a point of the standard normal distribution.", wrap((a) => phiInv(num(a[0]))));
FUNCTIONS.NORMDIST = FUNCTIONS["NORM.DIST"];
FUNCTIONS.NORMINV = FUNCTIONS["NORM.INV"];
FUNCTIONS.NORMSINV = FUNCTIONS["NORM.S.INV"];
def("Statistical", "STANDARDIZE", "STANDARDIZE(x, mean, standard_dev)", "How many standard deviations from the mean.", wrap((a) => (num(a[2]) <= 0 ? err("#NUM!") : (num(a[0]) - num(a[1])) / num(a[2]))));
def("Statistical", "CONFIDENCE.NORM", "CONFIDENCE.NORM(alpha, standard_dev, size)", "The margin either side of a mean.", wrap((a) => phiInv(1 - num(a[0]) / 2) * (num(a[1]) / Math.sqrt(int(a[2])))));
const lnFact = (n: number) => { let t = 0; for (let i = 2; i <= n; i++) t += Math.log(i); return t; };
def("Statistical", "BINOM.DIST", "BINOM.DIST(successes, trials, probability, cumulative)", "The chance of a number of successes.", wrap((a) => {
  const k = int(a[0]), n = int(a[1]), p = num(a[2]);
  if (k < 0 || k > n || p < 0 || p > 1) return err("#NUM!");
  const at = (i: number) => (p === 0 ? Number(i === 0) : p === 1 ? Number(i === n) : Math.exp(lnFact(n) - lnFact(i) - lnFact(n - i) + i * Math.log(p) + (n - i) * Math.log(1 - p)));
  return bool(a[3]) ? sum(Array.from({ length: k + 1 }, (_, i) => at(i))) : at(k);
}));
def("Statistical", "POISSON.DIST", "POISSON.DIST(x, mean, cumulative)", "The chance of a number of events.", wrap((a) => {
  const k = int(a[0]), m = num(a[1]);
  if (k < 0 || m <= 0) return err("#NUM!");
  const at = (i: number) => Math.exp(-m + i * Math.log(m) - lnFact(i));
  return bool(a[2]) ? sum(Array.from({ length: k + 1 }, (_, i) => at(i))) : at(k);
}));
def("Statistical", "EXPON.DIST", "EXPON.DIST(x, lambda, cumulative)", "The exponential distribution.", wrap((a) => {
  const x = num(a[0]), l = num(a[1]);
  return x < 0 || l <= 0 ? err("#NUM!") : bool(a[2]) ? 1 - Math.exp(-l * x) : l * Math.exp(-l * x);
}));

// ---------- text ----------

def("Text", "UNICODE", "UNICODE(text)", "The Unicode number of the first character.", wrap((a) => str(a[0]).codePointAt(0) ?? err("#VALUE!")));
const regex = (pattern: string, ci: boolean, flags = "") => {
  try {
    return new RegExp(pattern, `${flags}u${ci ? "i" : ""}`);
  } catch {
    throw err("#VALUE!", "The pattern isn't a valid regular expression.");
  }
};
def("Text", "REGEXTEST", "REGEXTEST(text, pattern, [case_sensitivity])", "TRUE if text matches a regular expression.", wrap((a) => regex(str(a[1]), int(a[2], 0) === 1).test(str(a[0]))));
def("Text", "REGEXEXTRACT", "REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity])", "Pulls out text that matches a pattern (mode 1 all matches, 2 groups).", wrap((a) => {
  const mode = int(a[2], 0);
  const re = regex(str(a[1]), int(a[3], 0) === 1, "g");
  const one = (v: Value): Value[] => {
    const all = [...chk(toText(v)).matchAll(re)];
    if (!all.length) return [err("#N/A")];
    return mode === 1 ? all.map((m) => m[0]) : mode === 2 ? all[0].slice(1).map((x) => x ?? "") : [all[0][0]];
  };
  const src = a[0].value();
  if (src instanceof Matrix) return new Matrix(src.rows.map((r) => r.map((v) => one(v)[0])));
  const r = one(src);
  return r.length === 1 ? r[0] : new Matrix(mode === 1 ? r.map((x) => [x]) : [r]);
}));
def("Text", "REGEXREPLACE", "REGEXREPLACE(text, pattern, replacement, [occurrence], [case_sensitivity])", "Replaces text that matches a pattern ($1 for the first group).", wrap((a) => {
  const nth = int(a[3], 0);
  const re = regex(str(a[1]), int(a[4], 0) === 1, "g");
  const s = str(a[0]), to = str(a[2]);
  if (!nth) return s.replace(re, to);
  const all = [...s.matchAll(re)];
  const m = all[nth > 0 ? nth - 1 : all.length + nth];
  if (!m) return s;
  const once = regex(str(a[1]), int(a[4], 0) === 1, "y");
  once.lastIndex = m.index;
  return s.replace(once, to);
}));
const quote = (v: Value, strict: boolean): string => (isErr(v) ? v.code : typeof v === "string" && strict ? `"${v.replace(/"/g, '""')}"` : (toText(v) as string));
def("Text", "VALUETOTEXT", "VALUETOTEXT(value, [format])", "Any value as text (format 1 adds quotes round text).", wrap((a) => quote(val(a[0]), int(a[1], 0) === 1)));
def("Text", "ARRAYTOTEXT", "ARRAYTOTEXT(array, [format])", "A whole range as text.", wrap((a) => {
  const strict = int(a[1], 0) === 1;
  const m = matrix(a[0]);
  return strict ? `{${m.rows.map((r) => r.map((v) => quote(v, true)).join(",")).join(";")}}` : [...m.values()].map((v) => quote(v, false)).join(", ");
}));

// ---------- dates ----------

/** Which days are the weekend: a number (1 = Saturday and Sunday, 11 = Sunday only …) or text such as "0000011" from Monday. */
function weekend(a: Arg | undefined): Set<number> {
  if (!has(a)) return new Set([0, 6]);
  const v = val(a);
  if (typeof v === "string") {
    if (!/^[01]{7}$/.test(v) || v === "1111111") throw err("#VALUE!");
    return new Set([...v].flatMap((ch, i) => (ch === "1" ? [(i + 1) % 7] : [])));
  }
  const n = int(a);
  if (n >= 1 && n <= 7) return new Set([(n + 5) % 7, (n + 6) % 7]);
  if (n >= 11 && n <= 17) return new Set([n - 11]);
  throw err("#NUM!");
}
def("Date & Time", "NETWORKDAYS.INTL", "NETWORKDAYS.INTL(start, end, [weekend], [holidays])", "Working days between two dates, with your own weekend.", wrap((a) => {
  let s = Math.floor(dateArg(a[0])), e = Math.floor(dateArg(a[1]));
  const sign = e < s ? -1 : 1;
  if (e < s) [s, e] = [e, s];
  const off = weekend(a[2]), hol = holidays(a[3]);
  let n = 0;
  for (let d = s; d <= e; d++) if (!off.has(serialToParts(d).dow) && !hol.has(d)) n++;
  return n * sign;
}));
def("Date & Time", "WORKDAY.INTL", "WORKDAY.INTL(start, days, [weekend], [holidays])", "The date a number of working days away, with your own weekend.", wrap((a) => {
  let d = Math.floor(dateArg(a[0])), n = int(a[1]);
  const off = weekend(a[2]), hol = holidays(a[3]), step = n < 0 ? -1 : 1;
  while (n) { d += step; if (!off.has(serialToParts(d).dow) && !hol.has(d)) n -= step; }
  return d;
}));
def("Date & Time", "DAYS360", "DAYS360(start, end, [european])", "Days between dates in a 360-day year.", wrap((a) => {
  const s = serialToParts(dateArg(a[0])), e = serialToParts(dateArg(a[1])), eu = bool(a[2]);
  const d1 = Math.min(s.d, 30);
  const d2 = eu ? Math.min(e.d, 30) : e.d === 31 && d1 === 30 ? 30 : e.d;
  return (e.y - s.y) * 360 + (e.m - s.m) * 30 + d2 - d1;
}));

// ---------- finance ----------

function flows(a: Arg, b: Arg): [number[], number[]] {
  const xs = numbers([a]), ds = numbers([b]);
  if (xs.length !== ds.length || !xs.length) throw err("#NUM!");
  return [xs, ds.map(Math.floor)];
}
const xnpv = (r: number, xs: number[], ds: number[]) => sum(xs.map((x, i) => x / (1 + r) ** ((ds[i] - ds[0]) / 365)));
def("Financial", "XNPV", "XNPV(rate, values, dates)", "Net present value for payments on given dates.", wrap((a) => { const [xs, ds] = flows(a[1], a[2]); const r = num(a[0]); return r <= -1 ? err("#NUM!") : xnpv(r, xs, ds); }));
def("Financial", "XIRR", "XIRR(values, dates, [guess])", "Rate of return for payments on given dates.", wrap((a) => {
  const [xs, ds] = flows(a[0], a[1]);
  if (!xs.some((x) => x > 0) || !xs.some((x) => x < 0)) return err("#NUM!");
  // Look outwards for a change of sign, then halve the gap.
  let lo = -0.9999, hi = 0.1;
  while (xnpv(lo, xs, ds) * xnpv(hi, xs, ds) > 0) { hi = hi * 2 + 1; if (hi > 1e9) return err("#NUM!"); }
  for (let i = 0; i < 200; i++) { const mid = (lo + hi) / 2; if (xnpv(lo, xs, ds) * xnpv(mid, xs, ds) <= 0) hi = mid; else lo = mid; }
  return (lo + hi) / 2;
}));
def("Financial", "MIRR", "MIRR(values, finance_rate, reinvest_rate)", "Rate of return when profits are reinvested.", wrap((a) => {
  const xs = numbers([a[0]]), f = num(a[1]), r = num(a[2]), n = xs.length;
  const pos = sum(xs.map((x, i) => (x > 0 ? x * (1 + r) ** (n - 1 - i) : 0))), neg = sum(xs.map((x, i) => (x < 0 ? x / (1 + f) ** i : 0)));
  return !pos || !neg ? err("#DIV/0!") : (pos / -neg) ** (1 / (n - 1)) - 1;
}));
def("Financial", "EFFECT", "EFFECT(nominal_rate, periods)", "The yearly rate after compounding (AER).", wrap((a) => { const n = int(a[1]); return n < 1 || num(a[0]) <= 0 ? err("#NUM!") : (1 + num(a[0]) / n) ** n - 1; }));
def("Financial", "NOMINAL", "NOMINAL(effective_rate, periods)", "The yearly rate before compounding.", wrap((a) => { const n = int(a[1]); return n < 1 || num(a[0]) <= 0 ? err("#NUM!") : ((1 + num(a[0])) ** (1 / n) - 1) * n; }));
def("Financial", "RRI", "RRI(periods, present, future)", "The growth rate that turns one amount into another.", wrap((a) => (num(a[0]) <= 0 || !num(a[1]) ? err("#NUM!") : (num(a[2]) / num(a[1])) ** (1 / num(a[0])) - 1)));
def("Financial", "PDURATION", "PDURATION(rate, present, future)", "How long an investment takes to reach a value.", wrap((a) => (num(a[0]) <= 0 ? err("#NUM!") : Math.log(num(a[2]) / num(a[1])) / Math.log(1 + num(a[0])))));
for (const [name, part, help] of [["CUMIPMT", "IPMT", "Interest paid between two periods."], ["CUMPRINC", "PPMT", "Loan paid off between two periods."]] as const) {
  def("Financial", name, `${name}(rate, nper, pv, start, end, type)`, help, wrap((a, ctx) => {
    let t = 0;
    for (let p = int(a[3]); p <= int(a[4]); p++) {
      const v = FUNCTIONS[part]([a[0], argOf(p), a[1], a[2], argOf(0), a[5] ?? argOf(0)], ctx);
      if (isErr(v)) return v;
      t += v as number;
    }
    return t;
  }));
}
def("Financial", "SYD", "SYD(cost, salvage, life, period)", "Sum-of-years'-digits depreciation.", wrap((a) => { const n = num(a[2]); return ((num(a[0]) - num(a[1])) * (n - num(a[3]) + 1) * 2) / (n * (n + 1)); }));
def("Financial", "DDB", "DDB(cost, salvage, life, period, [factor])", "Double-declining balance depreciation.", wrap((a) => {
  const cost = num(a[0]), salvage = num(a[1]), life = num(a[2]), period = num(a[3]), f = num(a[4], 2);
  if (period < 1 || period > life) return err("#NUM!");
  let book = cost, d = 0;
  for (let i = 1; i <= period; i++) { d = Math.max(0, Math.min((book * f) / life, book - salvage)); book -= d; }
  return d;
}));

// ---------- engineering ----------

for (const [base, name] of [[2, "BIN"], [8, "OCT"], [16, "HEX"]] as const) {
  def("Engineering", `DEC2${name}`, `DEC2${name}(number, [places])`, `A decimal number in base ${base}.`, wrap((a) => {
    const n = int(a[0]);
    const span = base === 2 ? 1024 : base ** 10;
    if (n < -span / 2 || n >= span / 2) return err("#NUM!");
    return (n < 0 ? n + span : n).toString(base).toUpperCase().padStart(n < 0 ? 10 : int(a[1], 0), "0");
  }));
  def("Engineering", `${name}2DEC`, `${name}2DEC(number)`, `A base ${base} number in decimal.`, wrap((a) => {
    const s = str(a[0]);
    const n = fromBase(s, base);
    const span = base === 2 ? 1024 : base ** 10;
    return s.length === 10 && n >= span / 2 ? n - span : n;
  }));
}
for (const [name, fn] of [["BITAND", (x: bigint, y: bigint) => x & y], ["BITOR", (x: bigint, y: bigint) => x | y], ["BITXOR", (x: bigint, y: bigint) => x ^ y]] as const) {
  def("Engineering", name, `${name}(number1, number2)`, `Bitwise ${name.slice(3)} of two numbers.`, wrap((a) => (num(a[0]) < 0 || num(a[1]) < 0 ? err("#NUM!") : Number(fn(BigInt(int(a[0])), BigInt(int(a[1])))))));
}
const UNITS: Record<string, [string, number]> = {
  g: ["mass", 1], kg: ["mass", 1000], mg: ["mass", 0.001], lbm: ["mass", 453.59237], ozm: ["mass", 28.349523125], stone: ["mass", 6350.29318], ton: ["mass", 907184.74], uk_ton: ["mass", 1016046.9088],
  m: ["length", 1], km: ["length", 1000], cm: ["length", 0.01], mm: ["length", 0.001], mi: ["length", 1609.344], Nmi: ["length", 1852], in: ["length", 0.0254], ft: ["length", 0.3048], yd: ["length", 0.9144],
  sec: ["time", 1], s: ["time", 1], mn: ["time", 60], min: ["time", 60], hr: ["time", 3600], day: ["time", 86400], d: ["time", 86400], yr: ["time", 31557600],
  l: ["volume", 1], L: ["volume", 1], ml: ["volume", 0.001], cl: ["volume", 0.01], tsp: ["volume", 0.00492892159375], tbs: ["volume", 0.01478676478125], cup: ["volume", 0.2365882365], pt: ["volume", 0.473176473], uk_pt: ["volume", 0.56826125], qt: ["volume", 0.946352946], gal: ["volume", 3.785411784], uk_gal: ["volume", 4.54609], m3: ["volume", 1000],
  m2: ["area", 1], km2: ["area", 1e6], ha: ["area", 1e4], uk_acre: ["area", 4046.8564224], ft2: ["area", 0.09290304], mi2: ["area", 2589988.110336], yd2: ["area", 0.83612736],
  J: ["energy", 1], kJ: ["energy", 1000], cal: ["energy", 4.1868], kcal: ["energy", 4186.8], Wh: ["energy", 3600], kWh: ["energy", 3.6e6], BTU: ["energy", 1055.05585262],
  "m/s": ["speed", 1], "m/h": ["speed", 1 / 3600], "km/h": ["speed", 1000 / 3600], mph: ["speed", 0.44704], kn: ["speed", 1852 / 3600],
  Pa: ["pressure", 1], kPa: ["pressure", 1000], atm: ["pressure", 101325], psi: ["pressure", 6894.757293168], W: ["power", 1], kW: ["power", 1000], HP: ["power", 745.69987158227],
  bit: ["data", 1], byte: ["data", 8], kbyte: ["data", 8000], Mbyte: ["data", 8e6], Gbyte: ["data", 8e9],
};
def("Engineering", "CONVERT", "CONVERT(number, from_unit, to_unit)", "Changes units, e.g. =CONVERT(5, \"mi\", \"km\"). Also C, F and K for temperature.", wrap((a) => {
  const x = num(a[0]), from = str(a[1]), to = str(a[2]);
  const toK: Record<string, (v: number) => number> = { C: (v) => v + 273.15, F: (v) => ((v - 32) * 5) / 9 + 273.15, K: (v) => v };
  const fromK: Record<string, (v: number) => number> = { C: (v) => v - 273.15, F: (v) => ((v - 273.15) * 9) / 5 + 32, K: (v) => v };
  if (toK[from] && fromK[to]) return +fromK[to](toK[from](x)).toPrecision(14);
  const p = UNITS[from], q = UNITS[to];
  return p && q && p[0] === q[0] ? (x * p[1]) / q[1] : err("#N/A", "Those units don't convert into each other.");
}));

// ---------- lookup & information ----------

def("Lookup", "LOOKUP", "LOOKUP(lookup_value, lookup_vector, [result_vector])", "Finds a value in a sorted list and gives the matching one.", wrap((a, ctx) => {
  const m = matrix(a[1]);
  const down = m.height >= m.width;
  const list = down ? m.rows.map((r) => [r[0]]) : [m.rows[0]];
  const res = has(a[2]) ? [...matrix(a[2]).values()] : down ? m.rows.map((r) => r[r.length - 1]) : m.rows[m.height - 1];
  const i = FUNCTIONS.MATCH([a[0], argOf(new Matrix(list))], ctx);
  return isErr(i) ? i : res[(scalar(i) as number) - 1] ?? err("#N/A");
}));
def("Lookup", "FORMULATEXT", "FORMULATEXT(reference)", "The formula in a cell, as text.", wrap((a, ctx) => {
  const r = refOf(a[0], ctx);
  const f = r && ctx.formula(r.sheet ?? ctx.sheet, r.r1, r.c1);
  return f ? `=${f}` : err("#N/A");
}));
def("Lookup", "HYPERLINK", "HYPERLINK(address, [friendly_name])", "Shows text for a web address or place in the workbook.", wrap((a) => (has(a[1]) ? val(a[1]) : str(a[0]))));
def("Information", "SHEET", "SHEET([name])", "The number of a sheet.", wrap((a, ctx) => {
  const r = has(a[0]) ? refOf(a[0], ctx) : null;
  const name = r ? r.sheet ?? ctx.sheet : has(a[0]) ? str(a[0]) : ctx.sheet;
  const i = ctx.sheetNames().findIndex((n) => n.toLowerCase() === name.toLowerCase());
  return i < 0 ? err("#N/A") : i + 1;
}));
def("Information", "SHEETS", "SHEETS()", "How many sheets the workbook has.", (_a, ctx) => ctx.sheetNames().length);
def("Information", "ISREF", "ISREF(value)", "TRUE if the value is a reference.", (a, ctx) => !!a[0] && !!refOf(a[0], ctx));

// ---------- databases ----------

/** Rows of a table (with headings) that meet a block of conditions laid out under the same headings. */
function database(a: Arg[]): Value[] {
  const db = matrix(a[0]), crit = matrix(a[2]);
  const headings = db.rows[0].map((h) => String(h ?? "").trim().toLowerCase());
  const f = val(a[1]);
  const col = typeof f === "number" ? f - 1 : headings.indexOf(String(f ?? "").trim().toLowerCase());
  if (col < 0 || col >= db.width) throw err("#VALUE!", "There is no column with that heading.");
  const tests = crit.rows.slice(1).map((r) => r.flatMap((c, j) => {
    const at = headings.indexOf(String(crit.get(0, j) ?? "").trim().toLowerCase());
    return c === null || c === "" || at < 0 ? [] : [{ at, ok: criteria(c) }];
  }));
  return db.rows.slice(1).filter((r) => tests.some((t) => t.every((x) => x.ok(r[x.at])))).map((r) => r[col]);
}
for (const [name, fn, help] of [["DSUM", "SUM", "Adds"], ["DAVERAGE", "AVERAGE", "Averages"], ["DCOUNT", "COUNT", "Counts the numbers in"], ["DCOUNTA", "COUNTA", "Counts the filled cells in"], ["DMAX", "MAX", "Largest value in"], ["DMIN", "MIN", "Smallest value in"], ["DPRODUCT", "PRODUCT", "Multiplies"]] as const) {
  def("Data", name, `${name}(database, field, criteria)`, `${help} a column for the rows that meet the conditions.`, wrap((a, ctx) => {
    const list = database(a).map((v) => [v]);
    return FUNCTIONS[fn]([argOf(new Matrix(list))], ctx);
  }));
}
def("Data", "DGET", "DGET(database, field, criteria)", "The one value that meets the conditions.", wrap((a, ctx) => {
  const list = database(a);
  return list.length === 1 ? list[0] : err(list.length ? "#NUM!" : "#VALUE!");
}));

