import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { Workbook, uid, type Chart, type ChartType } from "../src/renderer/engine/workbook";
import { CellError } from "../src/renderer/engine/values";
import { condFor } from "../src/renderer/features/condformat";
import { fromExcel, toExcel, withoutTables, type ExcelTable } from "../src/renderer/io/formulatext";
import { readXlsx, writeXlsx } from "../src/renderer/io/xlsx";

const defaults = { font: "Aptos Narrow", size: 11 };
const read = (b: Uint8Array) => readXlsx(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer, defaults);
const show = (v: unknown) => (v instanceof CellError ? v.code : v);

function book() {
  const wb = new Workbook();
  wb.transact("init", () => {
    const sh = wb.addSheet("My Data");
    wb.addSheet("Lists");
    [["Region", "Q1", "Q2"], ["North", 10, 20], ["South", 30, 5], ["East", 25, 15]].forEach((line, r) => line.forEach((v, c) => wb.setContent(sh, r, c, v)));
  });
  return wb;
}

const chart = (type: ChartType, extra: Partial<Chart> = {}): Chart => ({ id: uid("ch"), type, range: "A1:C4", title: `A "${type}" & more`, x: 310, y: 33, w: 420, h: 251, legend: true, seriesInColumns: true, ...extra });

describe("Excel charts", () => {
  it.each(["column", "bar", "line", "area", "pie", "doughnut", "scatter"] as const)("writes and reads back a %s chart", async (type) => {
    const wb = book();
    const c = chart(type, type === "pie" ? { range: "A1:B4", legend: false } : type === "column" ? { stacked: true, colors: ["#112233", "#445566"] } : {});
    wb.transact("chart", () => wb.sheets[0].charts.push(c));
    const back = (await read(await writeXlsx(wb))).sheets[0].charts;
    const { id: _, colors, ...want } = c;
    expect(back).toHaveLength(1);
    expect(back[0]).toMatchObject(want);
    expect(back[0].series).toBeUndefined();
    expect(back[0].colors?.slice(0, 2)).toEqual(colors);
  });
  it("keeps series that don't form one block", async () => {
    const wb = book();
    const series = [{ name: "Second", cats: "'My Data'!$A$2:$A$4", vals: "'My Data'!$C$2:$C$4" }, { nameRef: "'My Data'!$B$1", vals: "'My Data'!$B$2:$B$3" }];
    wb.transact("chart", () => wb.sheets[1].charts.push(chart("line", { series, range: "C2:C4" })));
    const back = await read(await writeXlsx(wb));
    expect(back.sheets[1].charts[0].series).toMatchObject(series);
    // The chart follows rows inserted on the sheet its data is on.
    back.transact("insert", () => back.insertRows(back.sheets[0], 1, 1));
    expect(back.sheets[1].charts[0].series![0].vals).toBe("'My Data'!$C$3:$C$5");
  });
  it("still opens charts saved by version 0.2", async () => {
    const zip = await JSZip.loadAsync(await writeXlsx(book()));
    zip.file("asd/charts.json", JSON.stringify({ "My Data": [chart("bar")] }));
    expect((await read(await zip.generateAsync({ type: "uint8array" }))).sheets[0].charts[0].type).toBe("bar");
  });
});

describe("spilling formulas in files", () => {
  it("round-trips them and marks them the way Excel does", async () => {
    const wb = book();
    wb.transact("f", () => {
      const sh = wb.sheets[0];
      wb.setContent(sh, 0, 5, null, 'SORT(FILTER(A2:C4,B2:B4>10),2,-1)');
      wb.setContent(sh, 6, 0, null, "SUM(F1#)");
      wb.setContent(sh, 7, 0, null, "LET(tax,0.2,B2*(1+tax))");
      wb.setCell(sh, 1, 9, { f: "B2:B4*2", one: true });
      wb.setContent(sh, 8, 0, null, "@A2:A9&\"x\"");
      wb.names.set("ADDVAT", "LAMBDA(x,x*1.2)");
      wb.setContent(sh, 9, 0, null, "ADDVAT(100)");
    });
    const bytes = await writeXlsx(wb);
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toMatch(/<c r="F1"[^>]* cm="1"><f t="array" ref="F1:H2">_xlfn\._xlws\.SORT\(_xlfn\._xlws\.FILTER\(/);
    expect(xml).toContain("SUM(_xlfn.ANCHORARRAY(F1))");
    expect(xml).toContain("_xlfn.LET(_xlpm.tax,0.2,B2*(1+_xlpm.tax))");
    expect(zip.file("xl/metadata.xml")).toBeTruthy();
    const back = await read(bytes);
    const sh = back.sheets[0];
    expect(back.getCell(sh, 0, 5)?.f).toBe("SORT(FILTER(A2:C4,B2:B4>10),2,-1)");
    expect(back.getCell(sh, 1, 5)).toBeUndefined();
    expect(back.value(sh, 1, 5)).toBe("East");
    expect(back.value(sh, 6, 0)).toBe(75);
    expect(back.value(sh, 7, 0)).toBe(12);
    expect(back.getCell(sh, 1, 9)).toMatchObject({ f: "B2:B4*2", one: true });
    expect(back.value(sh, 1, 9)).toBe(20);
    expect(back.value(sh, 9, 0)).toBeCloseTo(120, 9);
  });
  it.each(["SORT(A1:A3)", "SUM('My Data'!B2#)", "@A1:A3+1", "@INDEX(A1:A3,2)", "LAMBDA(x,y,x*y)(2,3)", "MAP(A1:A3,LAMBDA(v,v&\"_xlfn.\"))", "XLOOKUP(1,A:A,B:B)"])("%s", (f) => {
    expect(fromExcel(toExcel(f))).toBe(f);
  });
});

describe("references to Excel tables", () => {
  const t: ExcelTable = { name: "Sales", sheet: "Data", range: { r1: 0, c1: 0, r2: 10, c2: 2 }, columns: ["Item", "Net Price", "VAT"], headerRows: 1, totalRows: 1 };
  it.each([
    ["SUM(Sales[Net Price])", "SUM(Data!$B$2:$B$10)"],
    ["ROWS(Sales)", "ROWS(Data!$A$2:$C$10)"],
    ["Sales[[#Headers],[VAT]]", "Data!$C$1"],
    ["SUM(Sales[[#All],[Net Price]:[VAT]])", "SUM(Data!$B$1:$C$11)"],
    ['COUNTIF(Sales[Item],"Sales[Item]")', 'COUNTIF(Data!$A$2:$A$10,"Sales[Item]")'],
  ])("%s", (f, want) => expect(withoutTables(f, [t], { sheet: "Other", row: 4, col: 0 })).toBe(want));
  it("uses the formula's own row for @", () => {
    expect(withoutTables("[@[Net Price]]*0.2+Sales[[#This Row],[VAT]]", [t], { sheet: "Data", row: 4, col: 2 })).toBe("$B5*0.2+$C5");
  });
});

describe("rules, sparklines and hidden sheets", () => {
  it("round-trips data validation, sparklines and hidden sheets", async () => {
    const wb = book();
    wb.transact("rules", () => {
      const [sh, lists] = wb.sheets;
      sh.validations.push(
        { id: "a", range: "A2:A100", type: "list", op: "between", a: "North,South,East", allowBlank: true, strict: "stop", errorTitle: "Region", errorText: "Pick <one>" },
        { id: "b", range: "B2:C100", type: "whole", op: "between", a: "0", b: "=MAX(Lists!A1:A5)", allowBlank: false, strict: "warning", promptText: "Whole pounds" },
        { id: "c", range: "D2", type: "date", op: "greaterThan", a: "01/02/2026", allowBlank: true, strict: "stop" },
        { id: "d", range: "E1:E1048576", type: "custom", op: "between", a: "=LEN(E1)<5", allowBlank: true, strict: "stop" },
      );
      sh.sparklines.push({ id: "s", type: "column", cell: "D3", range: "B3:C3", color: "#107c41" }, { id: "t", type: "line", cell: "D4", range: "Lists!A1:A5", color: "#d13438" });
      lists.hidden = "hidden";
    });
    const back = await read(await writeXlsx(wb));
    const strip = (xs: { id: string }[]) => xs.map(({ id: _, ...x }) => JSON.parse(JSON.stringify(x)));
    expect(strip(back.sheets[0].validations)).toEqual(strip(wb.sheets[0].validations));
    expect(strip(back.sheets[0].sparklines).sort((a, b) => a.cell.localeCompare(b.cell))).toEqual(strip(wb.sheets[0].sparklines));
    expect(back.sheets[1].hidden).toBe("hidden");
    expect(back.lost).toEqual([]);
  });
  it("round-trips every kind of conditional format, in order", async () => {
    const wb = book();
    const style = { fill: "#ffc7ce", color: "#9c0006" };
    wb.transact("cf", () => {
      wb.sheets[0].cond = [
        { id: "1", range: "A2:A4 C2:C4", type: "text", op: "contains", a: "or", style },
        { id: "2", range: "A2:A4", type: "text", op: "begins", a: "N", style },
        { id: "3", range: "A2:C4", type: "formula", formula: '$B2>20', style },
        { id: "4", range: "B2:B4", type: "icons", set: "3Arrows", reverse: true },
        { id: "5", range: "B2:B4", type: "blank", style },
        { id: "6", range: "B2:B4", type: "error", style },
        { id: "7", range: "B2:B4", type: "cell", op: "gt", a: "=Lists!A1", style },
      ];
    });
    const back = await read(await writeXlsx(wb));
    const strip = (xs: { id: string }[]) => xs.map(({ id: _, ...x }) => JSON.parse(JSON.stringify(x)));
    expect(strip(back.sheets[0].cond)).toEqual(strip(wb.sheets[0].cond));
    const sh = back.sheets[0];
    expect(condFor(back, sh, 2, 0, "South")?.style?.fill).toBe("#ffc7ce");
    expect(condFor(back, sh, 1, 2, 20)?.style).toBeUndefined();
    expect([1, 2, 3].map((r) => condFor(back, sh, r, 1, back.value(sh, r, 1))?.icon?.index)).toEqual([2, 0, 0]);
  });
});

describe("inserting and deleting cells", () => {
  it("moves references, rules and charts with the cells", () => {
    const wb = book();
    const sh = wb.sheets[0];
    wb.transact("setup", () => {
      wb.setContent(sh, 0, 6, null, "SUM(B2:B4)+C4+SUM(A2:C4)");
      sh.validations.push({ id: "v", range: "B2:B4", type: "whole", op: "greaterThan", a: "=B2", allowBlank: true, strict: "stop" });
      sh.sparklines.push({ id: "s", type: "line", cell: "G2", range: "B2:B4", color: "#000000" });
    });
    wb.transact("insert", () => wb.shiftBlock(sh, { r1: 2, c1: 1, r2: 2, c2: 1 }, "down"));
    expect(wb.getCell(sh, 0, 6)?.f).toBe("SUM(B2:B5)+C4+SUM(A2:C4)");
    expect(sh.validations[0]).toMatchObject({ range: "B2:B5", a: "=B2" });
    expect(sh.sparklines[0].range).toBe("B2:B5");
    expect([wb.value(sh, 2, 1), wb.value(sh, 3, 1), wb.value(sh, 3, 2)]).toEqual([null, 30, 15]);
    wb.transact("delete", () => wb.shiftBlock(sh, { r1: 2, c1: 1, r2: 2, c2: 1 }, "up"));
    expect(wb.getCell(sh, 0, 6)?.f).toBe("SUM(B2:B4)+C4+SUM(A2:C4)");
    expect(show(wb.value(sh, 0, 6))).toBe(65 + 15 + 105);
  });
});
