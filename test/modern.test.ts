import { describe, expect, it } from "vitest";
import { Workbook } from "../src/renderer/engine/workbook";
import { CellError, Matrix } from "../src/renderer/engine/values";
import { FUNCTIONS, HELP } from "../src/renderer/engine/library";
import { parseRange } from "../src/renderer/engine/address";
import { offsetFormula } from "../src/renderer/engine/parser";

type Cells = Record<string, string | number | boolean>;

function book(cells: Cells = {}) {
  const wb = new Workbook();
  wb.transact("init", () => wb.addSheet("Sheet1"));
  put(wb, cells);
  return wb;
}
function put(wb: Workbook, cells: Cells) {
  wb.transact("put", () => {
    for (const [a, v] of Object.entries(cells)) {
      const { r1, c1 } = parseRange(a)!;
      if (typeof v === "string" && v.startsWith("=")) wb.setContent(wb.sheet, r1, c1, null, v.slice(1));
      else wb.setContent(wb.sheet, r1, c1, v === "" ? null : v);
    }
  });
}
const show = (v: unknown) => (v instanceof CellError ? v.code : v);
const at = (wb: Workbook, a: string) => {
  const { r1, c1 } = parseRange(a)!;
  return show(wb.value(wb.sheet, r1, c1));
};
/** The whole result of a formula, as rows. */
const all = (wb: Workbook, f: string) => {
  const v = wb.evaluate(f, wb.sheet, 90, 90);
  return v instanceof Matrix ? v.rows.map((r) => r.map(show)) : show(v);
};

const SALES: Cells = {
  A1: "Region", B1: "Product", C1: "Sales", D1: "Qty",
  A2: "North", B2: "Tea", C2: 10, D2: 1,
  A3: "South", B3: "Tea", C3: 20, D3: 2,
  A4: "North", B4: "Cake", C4: 30, D4: 3,
  A5: "South", B5: "Cake", C5: 40, D5: 4,
  A6: "North", B6: "Tea", C6: 50, D6: 5,
};

describe("long and large calculations", () => {
  it("works down a running balance of 30,000 rows", () => {
    const wb = book({ A1: 1 });
    wb.transact("fill", () => { for (let r = 1; r < 30000; r++) wb.setContent(wb.sheet, r, 0, null, `A${r}+1`); });
    expect(wb.value(wb.sheet, 29999, 0)).toBe(30000);
    expect(wb.evaluate("SUM(A1:A30000)", wb.sheet)).toBe(450015000);
  });
  it("copes with nested formulas in a long chain", () => {
    const wb = book({ A1: 1 });
    wb.transact("fill", () => { for (let r = 1; r < 5000; r++) wb.setContent(wb.sheet, r, 0, null, `IF(ISNUMBER(A${r}),IFERROR(ROUND(SUM(A${r},IF(TRUE,1,0)),2),0),0)`); });
    expect(wb.value(wb.sheet, 4999, 0)).toBe(5000);
  });
  it("finds the largest of 200,000 numbers", () => {
    const wb = book();
    wb.transact("fill", () => { for (let r = 0; r < 200000; r++) wb.setCell(wb.sheet, r, 0, { v: r }); });
    expect(all(wb, "MAX(A1:A200000)")).toBe(199999);
    expect(all(wb, "MIN(A1:A200000)")).toBe(0);
  });
  it("reports circles, short and very long", () => {
    const wb = book({ A1: "=B1", B1: "=A1" });
    expect(at(wb, "A1")).toBe("#CIRC!");
    wb.transact("fill", () => { for (let r = 0; r < 1000; r++) wb.setContent(wb.sheet, r, 3, null, `D${((r + 1) % 1000) + 1}+1`); });
    expect(at(wb, "D1")).toBe("#CIRC!");
    expect(at(wb, "D500")).toBe("#CIRC!");
  });
  it("looks up thousands of values quickly and correctly", () => {
    const wb = book();
    const n = 5000;
    wb.transact("fill", () => {
      for (let r = 0; r < n; r++) {
        wb.setCell(wb.sheet, r, 0, { v: `Key ${r}` });
        wb.setCell(wb.sheet, r, 1, { v: r * 2 });
        wb.setContent(wb.sheet, r, 3, null, `VLOOKUP("key ${n - 1 - r}",A$1:B$${n},2,FALSE)`);
        wb.setContent(wb.sheet, r, 4, null, `XLOOKUP("KEY ${r}",A$1:A$${n},B$1:B$${n})`);
      }
    });
    const t = performance.now();
    for (let r = 0; r < n; r++) {
      expect(wb.value(wb.sheet, r, 3)).toBe((n - 1 - r) * 2);
      expect(wb.value(wb.sheet, r, 4)).toBe(r * 2);
    }
    expect(performance.now() - t).toBeLessThan(5000);
  });
});

describe("spilling results", () => {
  it("fills the cells below and beside a formula", () => {
    const wb = book({ A1: "=SEQUENCE(3,2)", D1: "=SUM(A1:B3)", E1: "=SUM(A1#)", F1: "=ROWS(A1#)" });
    expect(["A1", "B1", "A2", "B2", "A3", "B3"].map((a) => at(wb, a))).toEqual([1, 2, 3, 4, 5, 6]);
    expect(at(wb, "D1")).toBe(21);
    expect(at(wb, "E1")).toBe(21);
    expect(at(wb, "F1")).toBe(3);
    expect(wb.used(wb.sheet)).toEqual({ rows: 3, cols: 6 });
    expect(wb.spillAt(wb.sheet, 2, 1)).toMatchObject({ row: 0, col: 0 });
  });
  it("shows #SPILL! when something is in the way, and recovers", () => {
    const wb = book({ A1: "=SEQUENCE(3)", A3: "x" });
    expect(at(wb, "A1")).toBe("#SPILL!");
    expect(at(wb, "A2")).toBe(null);
    put(wb, { A3: "" });
    expect(at(wb, "A3")).toBe(3);
    wb.undo();
    expect(at(wb, "A1")).toBe("#SPILL!");
  });
  it("lets spilled results feed other spilled results, in any order", () => {
    const wb = book({ C1: "=SORT(A1:A4,1,-1)", A1: "=SEQUENCE(4)", E1: "=C1#*10" });
    expect([1, 2, 3, 4].map((r) => at(wb, `C${r}`))).toEqual([4, 3, 2, 1]);
    expect([1, 2, 3, 4].map((r) => at(wb, `E${r}`))).toEqual([40, 30, 20, 10]);
  });
  it("spills ordinary functions given a range", () => {
    const wb = book({ A1: "apple", A2: "pear", B1: "=LEFT(A1:A2,2)", C1: "=A1:A2&\"!\"", D1: "=LEN(A1:A2)" });
    expect([at(wb, "B1"), at(wb, "B2"), at(wb, "C2"), at(wb, "D1"), at(wb, "D2")]).toEqual(["ap", "pe", "pear!", 5, 4]);
  });
  it("keeps one value for formulas from older workbooks", () => {
    const wb = book({ A1: 1, A2: 2, A3: 3 });
    wb.transact("old", () => {
      wb.setCell(wb.sheet, 1, 1, { f: "A1:A3*10", one: true });
      wb.setCell(wb.sheet, 2, 1, { f: "ROUND(A1:A3,0)", one: true });
    });
    expect([at(wb, "B1"), at(wb, "B2"), at(wb, "B3")]).toEqual([null, 20, 3]);
  });
  it("gives random numbers that agree with formulas reading them", () => {
    const wb = book({ A1: "=RANDARRAY(5)", C1: "=SUM(A1:A5)", D1: "=SUM(A1#)" });
    const total = [1, 2, 3, 4, 5].reduce((t, r) => t + (at(wb, `A${r}`) as number), 0);
    expect(at(wb, "C1")).toBeCloseTo(total, 12);
    expect(at(wb, "D1")).toBeCloseTo(total, 12);
  });
  it("moves a # reference with its cell", () => {
    expect(offsetFormula("SUM(A1#)", 1, 1)).toBe("SUM(B2#)");
  });
});

describe("modern functions", () => {
  const wb = book(SALES);
  it("filters, sorts and finds unique values", () => {
    expect(all(wb, 'FILTER(B2:C6,A2:A6="North")')).toEqual([["Tea", 10], ["Cake", 30], ["Tea", 50]]);
    expect(all(wb, 'FILTER(B2:C6,A2:A6="West","none")')).toBe("none");
    expect(all(wb, 'FILTER(B2:C6,A2:A6="West")')).toBe("#CALC!");
    expect(all(wb, "SORT(A2:C6,{1,3},{1,-1})")).toEqual([["North", "Tea", 50], ["North", "Cake", 30], ["North", "Tea", 10], ["South", "Cake", 40], ["South", "Tea", 20]]);
    expect(all(wb, "SORTBY(B2:B6,C2:C6,-1)")).toEqual([["Tea"], ["Cake"], ["Cake"], ["Tea"], ["Tea"]]);
    expect(all(wb, "UNIQUE(A2:B6)")).toEqual([["North", "Tea"], ["South", "Tea"], ["North", "Cake"], ["South", "Cake"]]);
    expect(all(wb, "UNIQUE({1;2;2;3},,TRUE)")).toEqual([[1], [3]]);
  });
  it("reshapes ranges", () => {
    expect(all(wb, "VSTACK({1,2},{3,4})")).toEqual([[1, 2], [3, 4]]);
    expect(all(wb, "HSTACK({1;2},{3;4})")).toEqual([[1, 3], [2, 4]]);
    expect(all(wb, "TAKE(C2:C6,-2)")).toEqual([[40], [50]]);
    expect(all(wb, "DROP(C2:D6,3,1)")).toEqual([[4], [5]]);
    expect(all(wb, "TOCOL({1,2;3,4})")).toEqual([[1], [2], [3], [4]]);
    expect(all(wb, "WRAPROWS({1,2,3},2,0)")).toEqual([[1, 2], [3, 0]]);
    expect(all(wb, "CHOOSECOLS(A2:D2,-1,1)")).toEqual([[1, "North"]]);
    expect(all(wb, 'TEXTSPLIT("a,b;c",",",";",,,"-")')).toEqual([["a", "b"], ["c", "-"]]);
  });
  it("runs LET and LAMBDA", () => {
    expect(all(wb, "LET(x,5,y,x*2,x+y)")).toBe(15);
    expect(all(wb, "LAMBDA(x,y,x*y)(3,4)")).toBe(12);
    expect(all(wb, "LET(double,LAMBDA(n,n*2),double(21))")).toBe(42);
    expect(all(wb, "MAP({1,2,3},LAMBDA(x,x^2))")).toEqual([[1, 4, 9]]);
    expect(all(wb, "REDUCE(0,C2:C6,LAMBDA(t,x,t+x))")).toBe(150);
    expect(all(wb, "SCAN(0,{1,2,3},LAMBDA(t,x,t+x))")).toEqual([[1, 3, 6]]);
    expect(all(wb, "BYROW(C2:D3,SUM)")).toEqual([[11], [22]]);
    expect(all(wb, "BYCOL(C2:D3,LAMBDA(c,MAX(c)))")).toEqual([[20, 2]]);
    expect(all(wb, "LAMBDA(x,x)")).toBe("#CALC!");
    expect(all(wb, "LAMBDA(x,x)(1,2)")).toBe("#VALUE!");
  });
  it("lets a named LAMBDA call itself", () => {
    const w = book();
    w.names.set("FACTORIAL", "LAMBDA(n,IF(n<2,1,n*FACTORIAL(n-1)))");
    expect(all(w, "FACTORIAL(10)")).toBe(3628800);
  });
  it("groups with GROUPBY", () => {
    expect(all(wb, "GROUPBY(A1:A6,C1:C6,SUM,3)")).toEqual([["Region", "Sales"], ["North", 90], ["South", 60], ["Total", 150]]);
    expect(all(wb, "GROUPBY(A1:A6,C1:C6,SUM,1,0,2)")).toEqual([["South", 60], ["North", 90]]);
    expect(all(wb, "GROUPBY(A1:B6,C1:C6,SUM,1,2)")).toEqual([["North", "Cake", 30], ["North", "Tea", 60], ["North", "", 90], ["South", "Cake", 40], ["South", "Tea", 20], ["South", "", 60], ["Grand Total", "", 150]]);
    expect(all(wb, 'GROUPBY(A1:A6,C1:C6,SUM,1,1,,B1:B6="Tea")')).toEqual([["North", 60], ["South", 20], ["Total", 80]]);
    expect(all(wb, "GROUPBY(A1:A6,C1:C6,PERCENTOF,1)")).toEqual([["North", 0.6], ["South", 0.4], ["Total", 1]]);
  });
  it("pivots with PIVOTBY", () => {
    expect(all(wb, "PIVOTBY(A1:A6,B1:B6,C1:C6,SUM,1)")).toEqual([["", "Cake", "Tea", "Total"], ["North", 30, 60, 90], ["South", 40, 20, 60], ["Total", 70, 80, 150]]);
  });
  it("follows references worked out by formulas", () => {
    expect(all(wb, "SUM(OFFSET(C1,1,0,5))")).toBe(150);
    expect(all(wb, 'INDIRECT("C"&3)')).toEqual([[20]]);
    expect(all(wb, 'SUM(INDIRECT("Sheet1!C2:C3"))')).toBe(30);
    expect(all(wb, "ROW(A2:A4)")).toEqual([[2], [3], [4]]);
    expect(all(wb, "SUMPRODUCT((MONTH(DATE(2026,{1,2,2},1))=2)*{10,20,30})")).toBe(50);
  });
});

describe("statistics, finance and engineering", () => {
  const wb = book({ A1: -10000, A2: 2750, A3: 4250, A4: 3250, A5: 2750, B1: 39448, B2: 39508, B3: 39751, B4: 39859, B5: 39904 });
  // Expected values are the worked examples in Microsoft's function reference.
  it.each([
    ["XIRR(A1:A5,B1:B5)", 0.373362535],
    ["XNPV(0.09,A1:A5,B1:B5)", 2086.647602],
    ["NORM.DIST(42,40,1.5,TRUE)", 0.9087888],
    ["NORM.S.INV(0.908789)", 1.3333347],
    ["EFFECT(0.0525,4)", 0.0535427],
    ["MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)", 0.126094],
    ["BINOM.DIST(6,10,0.5,FALSE)", 0.2050781],
    ["POISSON.DIST(2,5,TRUE)", 0.124652],
    ["DDB(2400,300,10,1,2)", 480],
    ["CUMIPMT(0.09/12,360,125000,13,24,0)", -11135.23213],
    ["CUMPRINC(0.09/12,360,125000,13,24,0)", -934.1071234],
    ["SKEW(3,4,5,2,3,4,5,6,4,7)", 0.359543071],
    ["KURT(3,4,5,2,3,4,5,6,4,7)", -0.151799637],
    ["CONVERT(68,\"F\",\"C\")", 20],
    ["CONVERT(1,\"lbm\",\"kg\")", 0.45359237],
    ["GEOMEAN(4,5,8,7,11,4,3)", 5.476987],
    ["CONFIDENCE.NORM(0.05,2.5,50)", 0.692951912],
    ["MDETERM({1,3,8,5;1,3,6,1;1,1,1,0;7,3,10,2})", 88],
  ])("%s", (f, want) => {
    expect(all(wb, f)).toBeCloseTo(want, 5);
  });
  it("handles text, bases and dates", () => {
    expect(all(wb, "ROMAN(1994)")).toBe("MCMXCIV");
    expect(all(wb, 'ARABIC("MCMXCIV")')).toBe(1994);
    expect(all(wb, "DEC2BIN(-100)")).toBe("1110011100");
    expect(all(wb, 'HEX2DEC("FFFFFFFF5B")')).toBe(-165);
    expect(all(wb, 'REGEXEXTRACT("Order 1234 of 99","\\d+")')).toBe("1234");
    expect(all(wb, 'REGEXREPLACE("07700 900123","\\s","")')).toBe("07700900123");
    expect(all(wb, "NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))")).toBe(22);
    expect(all(wb, "NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,{38719,38733})")).toBe(22);
  });
});

describe("SUBTOTAL", () => {
  it("leaves out filtered and hidden rows, and other subtotals", () => {
    const wb = book({ A1: "n", A2: 1, A3: 2, A4: 4, A5: "=SUBTOTAL(9,A2:A4)", B1: "=SUBTOTAL(9,A2:A5)", B2: "=SUBTOTAL(109,A2:A4)" });
    expect(at(wb, "B1")).toBe(7);
    wb.transact("hide", () => wb.sheet.hiddenRows.add(2));
    expect([at(wb, "B1"), at(wb, "B2")]).toEqual([7, 5]);
    wb.transact("filter", () => { wb.sheet.filter = { range: parseRange("A1:A4")!, hidden: { 0: ["2"] } }; });
    expect(at(wb, "B1")).toBe(5);
  });
});

it("has help for the functions people pick from the list", () => {
  const missing = Object.keys(FUNCTIONS).filter((n) => !HELP[n]);
  // Only alternative names for the same function go without their own entry.
  expect(missing.every((n) => n.includes(".") || ["PEARSON", "NORMDIST", "NORMINV", "NORMSINV"].includes(n))).toBe(true);
  expect(Object.keys(FUNCTIONS).length).toBeGreaterThan(290);
});
