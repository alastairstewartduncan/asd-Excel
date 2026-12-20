import { describe, expect, it } from "vitest";
import { Workbook } from "../src/renderer/engine/workbook";
import { formatValue, parseInput, stepDecimals } from "../src/renderer/engine/format";
import { offsetFormula } from "../src/renderer/engine/parser";
import { dateToSerial, serialToParts, parseDateText } from "../src/renderer/engine/values";

function book() {
  const wb = new Workbook();
  wb.transact("init", () => wb.addSheet("Sheet1"));
  return wb;
}

function put(wb: Workbook, cells: Record<string, string | number | boolean>) {
  wb.transact("put", () => {
    for (const [a, v] of Object.entries(cells)) {
      const m = /^([A-Z]+)(\d+)$/.exec(a)!;
      const col = m[1].split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
      const row = +m[2] - 1;
      if (typeof v === "string" && v.startsWith("=")) wb.setContent(wb.sheet, row, col, null, v.slice(1));
      else wb.setContent(wb.sheet, row, col, v as never);
    }
  });
}

const calc = (wb: Workbook, f: string) => {
  const v = wb.evaluate(f, wb.sheet, 50, 50);
  return v instanceof Object && "rows" in v ? (v as { rows: unknown[][] }).rows[0][0] : v;
};

describe("formulas", () => {
  const wb = book();
  put(wb, { A1: 10, A2: 20, A3: 30, B1: "apple", B2: "banana", B3: "cherry", C1: 1.5, C2: true, C3: "x" });

  it("does arithmetic with precedence", () => {
    expect(calc(wb, "1+2*3")).toBe(7);
    expect(calc(wb, "(1+2)*3")).toBe(9);
    expect(calc(wb, "-2^2")).toBe(4);
    expect(calc(wb, "2^3^2")).toBe(64);
    expect(calc(wb, "10%")).toBe(0.1);
    expect(calc(wb, '"a"&"b"&1')).toBe("ab1");
    expect(calc(wb, "1/0")).toMatchObject({ code: "#DIV/0!" });
    expect(calc(wb, "0.1+0.2=0.3")).toBe(true);
  });
  it("sums and averages ranges", () => {
    expect(calc(wb, "SUM(A1:A3)")).toBe(60);
    expect(calc(wb, "SUM(A:A)")).toBe(60);
    expect(calc(wb, "AVERAGE(A1:A3)")).toBe(20);
    expect(calc(wb, "COUNT(A1:C3)")).toBe(4);
    expect(calc(wb, "COUNTA(A1:C3)")).toBe(9);
    expect(calc(wb, "MAX(A1:A3,99)")).toBe(99);
    expect(calc(wb, 'SUMIF(A1:A3,">15")')).toBe(50);
    expect(calc(wb, 'COUNTIF(B1:B3,"b*")')).toBe(1);
    expect(calc(wb, 'SUMIFS(A1:A3,B1:B3,"<>banana",A1:A3,">=10")')).toBe(40);
    expect(calc(wb, "SUMPRODUCT(A1:A3,A1:A3)")).toBe(1400);
    expect(calc(wb, "SUMPRODUCT((A1:A3>15)*A1:A3)")).toBe(50);
  });
  it("looks things up", () => {
    expect(calc(wb, 'VLOOKUP(20,A1:B3,2,FALSE)')).toBe("banana");
    expect(calc(wb, 'VLOOKUP(25,A1:B3,2)')).toBe("banana");
    expect(calc(wb, 'XLOOKUP("cherry",B1:B3,A1:A3)')).toBe(30);
    expect(calc(wb, 'XLOOKUP("kiwi",B1:B3,A1:A3,"none")')).toBe("none");
    expect(calc(wb, 'INDEX(A1:B3,2,2)')).toBe("banana");
    expect(calc(wb, 'MATCH("cherry",B1:B3,0)')).toBe(3);
    expect(calc(wb, 'IFERROR(VLOOKUP(99,A1:B3,2,FALSE),"missing")')).toBe("missing");
  });
  it("handles text and logic", () => {
    expect(calc(wb, 'LEFT("Hello",2)&RIGHT("World",3)')).toBe("Herld");
    expect(calc(wb, 'PROPER("hello wORLD")')).toBe("Hello World");
    expect(calc(wb, 'TEXT(1234.5,"#,##0.00")')).toBe("1,234.50");
    expect(calc(wb, 'TEXTJOIN(", ",TRUE,B1:B3)')).toBe("apple, banana, cherry");
    expect(calc(wb, 'IF(A1>5,"big","small")')).toBe("big");
    expect(calc(wb, 'AND(A1>5,A2<5)')).toBe(false);
    expect(calc(wb, 'IFS(A1>50,"a",A1>5,"b")')).toBe("b");
    expect(calc(wb, 'SUBSTITUTE("a-b-c","-","+")')).toBe("a+b+c");
  });
  it("handles dates and money", () => {
    expect(calc(wb, "DATE(2024,2,29)")).toBe(45351);
    expect(calc(wb, "YEAR(45351)")).toBe(2024);
    expect(calc(wb, "EOMONTH(DATE(2024,1,15),1)")).toBe(dateToSerial(2024, 2, 29));
    expect(calc(wb, 'DATEDIF(DATE(2000,5,10),DATE(2024,5,9),"Y")')).toBe(23);
    expect(calc(wb, "NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31))")).toBe(23);
    expect(calc(wb, "ROUND(PMT(0.05/12,360,200000),2)")).toBe(-1073.64);
    expect(calc(wb, "ROUND(2.675,2)")).toBe(2.68);
  });
  it("recalculates dependents and catches circular references", () => {
    put(wb, { D1: "=A1*2", D2: "=D1+1" });
    expect(wb.value(wb.sheet, 1, 3)).toBe(21);
    put(wb, { A1: 100 });
    expect(wb.value(wb.sheet, 1, 3)).toBe(201);
    put(wb, { E1: "=E2", E2: "=E1" });
    expect(wb.value(wb.sheet, 0, 4)).toMatchObject({ code: "#CIRC!" });
  });
  it("undoes and redoes", () => {
    const w = book();
    put(w, { A1: 1 });
    put(w, { A1: 2 });
    expect(w.value(w.sheet, 0, 0)).toBe(2);
    w.undo();
    expect(w.value(w.sheet, 0, 0)).toBe(1);
    w.redo();
    expect(w.value(w.sheet, 0, 0)).toBe(2);
  });
  it("adjusts references when rows are inserted and deleted", () => {
    const w = book();
    put(w, { A1: 1, A2: 2, A3: 3, B1: "=SUM(A1:A3)", B2: "=A3" });
    w.transact("ins", () => w.insertRows(w.sheet, 1, 2));
    expect(w.getCell(w.sheet, 0, 1)!.f).toBe("SUM(A1:A5)");
    expect(w.getCell(w.sheet, 3, 1)!.f).toBe("A5");
    w.transact("del", () => w.deleteRows(w.sheet, 4, 1));
    expect(w.getCell(w.sheet, 3, 1)!.f).toBe("#REF!");
    expect(w.getCell(w.sheet, 0, 1)!.f).toBe("SUM(A1:A4)");
  });
  it("renames sheets inside formulas", () => {
    const w = book();
    w.transact("add", () => w.addSheet("Data"));
    put(w, { A1: "=Data!A1+'Data'!B2" });
    w.transact("rename", () => w.renameSheet(w.sheets[1], "My Data"));
    expect(w.getCell(w.sheet, 0, 0)!.f).toBe("'My Data'!A1+'My Data'!B2");
  });
  it("sorts", () => {
    const w = book();
    put(w, { A1: "Name", A2: "c", A3: "a", A4: "b", B2: 3, B3: 1, B4: 2 });
    w.transact("sort", () => w.sortRange(w.sheet, { r1: 0, c1: 0, r2: 3, c2: 1 }, [{ col: 0, desc: false }], true));
    expect([1, 2, 3].map((r) => w.value(w.sheet, r, 0))).toEqual(["a", "b", "c"]);
    expect([1, 2, 3].map((r) => w.value(w.sheet, r, 1))).toEqual([1, 2, 3]);
  });
});

describe("reference offsets", () => {
  it("moves relative references only", () => {
    expect(offsetFormula("A1+$B$2+C$3+$D4", 1, 1)).toBe("B2+$B$2+D$3+$D5");
    expect(offsetFormula("SUM(A1:B2)", 2, 0)).toBe("SUM(A3:B4)");
    expect(offsetFormula("A1", -1, 0)).toBe("#REF!");
    expect(offsetFormula("Sheet2!A1*2", 0, 1)).toBe("Sheet2!B1*2");
    expect(offsetFormula('"A1"&A1', 1, 0)).toBe('"A1"&A2');
  });
});

describe("number formats", () => {
  it("formats numbers", () => {
    expect(formatValue(1234.567, "#,##0.00").text).toBe("1,234.57");
    expect(formatValue(-1234.5, "£#,##0.00;[Red]-£#,##0.00")).toEqual({ text: "-£1,234.50", color: "#ff0000" });
    expect(formatValue(0.125, "0.0%").text).toBe("12.5%");
    expect(formatValue(1234567, "#,##0,\"K\"").text).toBe("1,235K");
    expect(formatValue(0, '_-£* #,##0.00_-;-£* #,##0.00_-;_-£* "-"??_-;_-@_-').text.trim()).toBe("£ -");
    expect(formatValue(12345.678, "0.00E+00").text).toBe("1.23E+04");
    expect(formatValue(1.5, "# ?/?").text).toBe("1 1/2");
    expect(formatValue(5, "000").text).toBe("005");
    expect(formatValue(1/3, "General").text).toBe("0.333333333");
    expect(formatValue(-5, "0").text).toBe("-5");
  });
  it("formats dates and times", () => {
    const d = dateToSerial(2026, 12, 25) + 0.5625;
    expect(formatValue(d, "dd/mm/yyyy").text).toBe("25/12/2026");
    expect(formatValue(d, "d mmmm yyyy").text).toBe("25 December 2026");
    expect(formatValue(d, "dddd").text).toBe("Friday");
    expect(formatValue(d, "hh:mm").text).toBe("13:30");
    expect(formatValue(d, "h:mm AM/PM").text).toBe("1:30 PM");
    expect(formatValue(1.25, "[h]:mm").text).toBe("30:00");
    expect(serialToParts(60)).toMatchObject({ y: 1900, m: 2, d: 29 });
    expect(parseDateText("25/12/2026")).toBe(dateToSerial(2026, 12, 25));
  });
  it("understands typed input", () => {
    expect(parseInput("12%")).toEqual({ value: 0.12, format: "0%" });
    expect(parseInput("£1,200.50")).toEqual({ value: 1200.5, format: "£#,##0.00" });
    expect(parseInput("1,000")).toEqual({ value: 1000, format: "#,##0" });
    expect(parseInput("01/02/2024").format).toBe("dd/mm/yyyy");
    expect(parseInput("hello")).toEqual({ value: "hello" });
    expect(parseInput("'123")).toEqual({ value: "123" });
    expect(parseInput("TRUE")).toEqual({ value: true });
  });
  it("steps decimals", () => {
    expect(stepDecimals("0.00", 1)).toBe("0.000");
    expect(stepDecimals("0.00", -1)).toBe("0.0");
    expect(stepDecimals("0.0", -1)).toBe("0");
    expect(stepDecimals(undefined, 1, 5)).toBe("0.0");
  });
});
