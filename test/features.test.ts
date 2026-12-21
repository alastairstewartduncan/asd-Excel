// Pivot formulas, Goal Seek, sparkline ranges and the Workbook Check.
import { describe, expect, it } from "vitest";
import { Workbook } from "../src/renderer/engine/workbook";
import { Matrix, type Value } from "../src/renderer/engine/values";
import { pivotFormula, pivotProblem, readPivot, sourceText, type PivotDef } from "../src/renderer/features/pivotformula";
import { goalSeek, solve } from "../src/renderer/features/goalseek";
import { readXlsx, writeXlsx } from "../src/renderer/io/xlsx";
import { pairUp } from "../src/renderer/features/sparklines";
import { checkWorkbook, fixFindings } from "../src/renderer/features/check";

function book(rows: (string | number | null)[][], name = "Data") {
  const wb = new Workbook();
  wb.transact("setup", () => {
    const sh = wb.addSheet(name);
    rows.forEach((l, r) => l.forEach((v, c) => (typeof v === "string" && v.startsWith("=") ? wb.setContent(sh, r, c, null, v.slice(1)) : wb.setContent(sh, r, c, v))));
  });
  return wb;
}

const sales = () => book([["Region", "Product", "Sales", "Qty"], ["North", "Tea", 10, 1], ["South", "Tea", 25, 2], ["North", "Cake", 30, 3], ["South", "Cake", 5, 4]]);
const table = (wb: Workbook, f: string): Value[][] => {
  const v = wb.evaluate(f, wb.sheets[0], 40, 20);
  if (!(v instanceof Matrix)) throw new Error(`${f} gave ${JSON.stringify(v)}`);
  return v.rows;
};

describe("pivot tables", () => {
  const base: PivotDef = { source: "Data!$A$1:$D$5", rows: [1], values: [{ field: 3, fn: "SUM" }], totals: true, sort: "label" };
  it("adds up by group, with a total", () => {
    expect(table(sales(), pivotFormula(base))).toEqual([["Region", "Sales"], ["North", 40], ["South", 30], ["Total", 70]]);
  });
  it("puts the largest or smallest first", () => {
    expect(table(sales(), pivotFormula({ ...base, rows: [2], sort: "largest", totals: false })).map((r) => r[0])).toEqual(["Product", "Cake", "Tea"].sort((a, b) => (a === "Product" ? -1 : b === "Product" ? 1 : 0)));
    expect(table(sales(), pivotFormula({ ...base, sort: "smallest", totals: false })).map((r) => r[1])).toEqual(["Sales", 30, 40]);
  });
  it("puts a field across the top", () => {
    expect(table(sales(), pivotFormula({ ...base, across: 2 }))).toEqual([["Region", "Cake", "Tea", "Total"], ["North", 30, 10, 40], ["South", 5, 25, 30], ["Total", 35, 35, 70]]);
  });
  it("works out different things from different fields", () => {
    const f = pivotFormula({ ...base, values: [{ field: 3, fn: "SUM" }, { field: 4, fn: "MAX" }] });
    expect(table(sales(), f)).toEqual([["Region", "Sales", "Qty"], ["North", 40, 3], ["South", 30, 4], ["Total", 70, 4]]);
  });
  it("can leave rows out", () => {
    expect(table(sales(), pivotFormula({ ...base, filter: { field: 2, value: "Tea" } }))).toEqual([["Region", "Sales"], ["North", 10], ["South", 25], ["Total", 35]]);
  });
  it("reads every layout back from its formula", () => {
    const layouts: PivotDef[] = [
      base, { ...base, across: 2 }, { ...base, rows: [1, 2], totals: false, sort: "largest" }, { ...base, sort: "smallest" },
      { ...base, values: [{ field: 3, fn: "SUM" }, { field: 3, fn: "AVERAGE" }] }, { ...base, values: [{ field: 3, fn: "SUM" }, { field: 4, fn: "SUM" }], across: 2 },
      { ...base, values: [{ field: 3, fn: "SUM" }, { field: 4, fn: "MAX" }] }, { ...base, filter: { field: 2, value: 'He said "hi"' } }, { ...base, across: 2, filter: { field: 4, value: 3 } },
      { ...base, source: "TRIMRANGE('My, data'!$A:$D)" },
    ];
    for (const p of layouts) expect(readPivot(pivotFormula(p))).toEqual({ across: undefined, filter: undefined, ...p });
    expect(readPivot("SUM(A1:A3)")).toBeNull();
  });
  it("counts rows added later when the table has its columns to itself", () => {
    const wb = sales();
    const sh = wb.sheets[0];
    const src = sourceText(wb, sh, { r1: 0, c1: 0, r2: 4, c2: 3 });
    expect(src).toBe("TRIMRANGE(Data!$A:$D)");
    wb.transact("add", () => ["West", "Tea", 100, 1].forEach((v, c) => wb.setContent(sh, 5, c, v)));
    expect(table(wb, pivotFormula({ ...base, source: src })).at(-1)).toEqual(["Total", 170]);
    expect(sourceText(wb, sh, { r1: 0, c1: 0, r2: 3, c2: 3 })).toBe("Data!$A$1:$D$4");
  });
  it("is still a live pivot table after saving and opening", async () => {
    const wb = sales();
    const p: PivotDef = { ...base, source: "TRIMRANGE(Data!$A:$D)", across: 2, sort: "largest", filter: { field: 4, value: 3 } };
    wb.transact("pivot", () => wb.setContent(wb.addSheet("Pivot"), 2, 0, null, pivotFormula(p)));
    const back = await readXlsx((await writeXlsx(wb)).slice().buffer as ArrayBuffer, { font: "Calibri", size: 11 });
    const sh = back.sheetByName("Pivot")!;
    expect(readPivot(back.getCell(sh, 2, 0)!.f!)).toEqual(p);
    expect(back.value(sh, 3, 1)).toBe(30);
    expect(back.lost).toEqual([]);
  });
  it("says when a layout can't be made", () => {
    expect(pivotProblem({ ...base, across: 2, values: [{ field: 3, fn: "SUM" }, { field: 4, fn: "MAX" }] })).toMatch(/same/);
    expect(pivotProblem(base)).toBeNull();
  });
});

describe("Goal Seek", () => {
  it("finds inputs, and says when there isn't one", () => {
    expect(solve((x) => x * 3, 12, 0).x).toBeCloseTo(4, 8);
    expect(solve((x) => x * x, 2, 1).x).toBeCloseTo(Math.SQRT2, 8);
    expect(solve((x) => x * x + 1, 0, 1).found).toBe(false);
    expect(solve((x) => (x ? 1 / x : null), 0, 1).found).toBe(false);
  });
  it("works through formulas and leaves the sheet alone", () => {
    const wb = book([["Price", 10], ["Units", 100], ["Takings", "=B1*B2"], ["Loan", "=PMT(B6/12,240,-B7)"], [null], ["Rate", 0.05], ["Amount", 100000]]);
    const sh = wb.sheets[0];
    expect(goalSeek(wb, sh, { row: 2, col: 1 }, 1500, { row: 0, col: 1 })).toEqual({ x: 15, found: true });
    const loan = goalSeek(wb, sh, { row: 3, col: 1 }, 800, { row: 5, col: 1 });
    expect(loan.found).toBe(true);
    expect(loan.x).toBeGreaterThan(0.07);
    expect(wb.value(sh, 0, 1)).toBe(10);
    expect(wb.value(sh, 2, 1)).toBe(1000);
  });
});

describe("sparkline ranges", () => {
  it("gives each cell its own row or column", () => {
    expect(pairUp({ r1: 1, c1: 1, r2: 3, c2: 5 }, { r1: 1, c1: 6, r2: 3, c2: 6 })).toEqual([{ cell: "G2", range: "B2:F2" }, { cell: "G3", range: "B3:F3" }, { cell: "G4", range: "B4:F4" }]);
    expect(pairUp({ r1: 0, c1: 0, r2: 4, c2: 1 }, { r1: 5, c1: 0, r2: 5, c2: 1 })?.[1]).toEqual({ cell: "B6", range: "B1:B5" });
    expect(pairUp({ r1: 0, c1: 0, r2: 4, c2: 1 }, { r1: 0, c1: 3, r2: 2, c2: 3 })).toBeNull();
  });
});

describe("Workbook Check", () => {
  const wrong = () => book([
    ["Item", "Net", "VAT", "Code"], ["A", 10, "=B2*0.2", "0123"], ["B", 20, "=B3*0.2", "x"], ["C ", "30", "=B4*0.25", "y"], ["D", 40, "=B5*0.2", "z"], ["E", 50, "=B6*0.2", null], ["F", 60, 12, null], ["G", 70, "=B8*0.2", null], ["H", 80, "=B9*0.2", null], ["Total", "=SUM(B2:B7)", "=1/0", "=C10+1"],
  ]);
  it("finds each kind of mistake once", () => {
    const found = checkWorkbook(wrong()).map((x) => `${x.kind} ${x.row + 1},${x.col + 1}`).sort();
    expect(found).toEqual(["error 10,3", "odd 4,3", "short 10,2", "spaces 4,1", "text 4,2", "typed 7,3"].sort());
  });
  it("puts them right", () => {
    const wb = wrong();
    wb.transact("fix", () => fixFindings(wb, checkWorkbook(wb)));
    const sh = wb.sheets[0];
    expect(checkWorkbook(wb).map((x) => x.kind)).toEqual(["error"]);
    expect(wb.value(sh, 9, 1)).toBe(360);
    expect(wb.getCell(sh, 3, 2)?.f).toBe("B4*0.2");
    expect(wb.getCell(sh, 6, 2)?.f).toBe("B7*0.2");
    expect(wb.getCell(sh, 1, 3)?.v).toBe("0123");
    wb.undo();
    expect(checkWorkbook(wb)).toHaveLength(6);
  });
  it("leaves a tidy sheet alone", () => {
    expect(checkWorkbook(book([["Q", 1, 2, 3], ["Sub", "=SUM(B1:B1)", "=SUM(C1:C1)", "=SUM(D1:D1)"], ["Tel", "07700 900123", "01234", null]]))).toEqual([]);
  });
});
