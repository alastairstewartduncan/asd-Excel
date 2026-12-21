import { describe, expect, it } from "vitest";
import { Workbook, uid } from "../src/renderer/engine/workbook";
import { readXlsx, writeXlsx } from "../src/renderer/io/xlsx";
import { parseDelimitedText, readDelimited, sniffDelimiter, writeDelimited } from "../src/renderer/io/text";
import { extractFormula, extractTable } from "../src/renderer/panels/ai";

const defaults = { font: "Aptos Narrow", size: 11 };

function sample() {
  const wb = new Workbook();
  wb.transact("init", () => {
    const sh = wb.addSheet("Data");
    wb.addSheet("Summary");
    wb.setContent(sh, 0, 0, "Item");
    wb.setContent(sh, 0, 1, "Price");
    wb.setContent(sh, 1, 0, "Tea");
    wb.setContent(sh, 1, 1, 2.5);
    wb.setContent(sh, 2, 0, "Cake");
    wb.setContent(sh, 2, 1, 3.75);
    wb.setContent(sh, 3, 1, null, "SUM(B2:B3)");
    wb.styleRange(sh, { r1: 0, c1: 0, r2: 0, c2: 1 }, (s) => ({ ...s, bold: true, fill: "#107c41", color: "#ffffff" }));
    wb.styleRange(sh, { r1: 1, c1: 1, r2: 3, c2: 1 }, (s) => ({ ...s, numFmt: '"£"#,##0.00' }));
    sh.merges.push({ r1: 5, c1: 0, r2: 5, c2: 2 });
    sh.colWidths.set(0, 150);
    sh.freeze = { rows: 1, cols: 0 };
    sh.cond.push({ id: uid("cf"), range: "B2:B3", type: "cell", op: "gt", a: "3", style: { fill: "#ffc7ce", color: "#9c0006" } });
    sh.charts.push({ id: uid("ch"), type: "pie", range: "A1:B3", title: "Prices", x: 300, y: 20, w: 400, h: 260, legend: true, seriesInColumns: true });
    wb.patchCell(sh, 1, 0, { note: "Breakfast tea" });
    wb.setContent(wb.sheets[1], 0, 0, null, "Data!B4*2");
    wb.names.set("TOTAL", "Data!$B$4");
  });
  return wb;
}

describe("xlsx", () => {
  it("round-trips values, formulas, styles, layout, charts and names", async () => {
    const bytes = await writeXlsx(sample());
    expect(bytes.byteLength).toBeGreaterThan(3000);
    const wb = await readXlsx(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer, defaults);
    const [sh, sum] = wb.sheets;
    expect(wb.sheets.map((s) => s.name)).toEqual(["Data", "Summary"]);
    expect(wb.getCell(sh, 3, 1)?.f).toBe("SUM(B2:B3)");
    expect(wb.value(sh, 3, 1)).toBe(6.25);
    expect(wb.value(sum, 0, 0)).toBe(12.5);
    expect(wb.getCell(sh, 0, 0)?.s).toMatchObject({ bold: true, fill: "#107c41", color: "#ffffff" });
    expect(wb.getCell(sh, 1, 1)?.s?.numFmt).toBe('"£"#,##0.00');
    expect(sh.merges).toEqual([{ r1: 5, c1: 0, r2: 5, c2: 2 }]);
    expect(Math.abs((sh.colWidths.get(0) ?? 0) - 150)).toBeLessThanOrEqual(2);
    expect(sh.freeze).toEqual({ rows: 1, cols: 0 });
    expect(sh.cond).toHaveLength(1);
    expect(sh.charts[0]).toMatchObject({ type: "pie", range: "A1:B3", title: "Prices" });
    expect(wb.getCell(sh, 1, 0)?.note).toBe("Breakfast tea");
    expect(wb.names.get("TOTAL")).toBe("Data!$B$4");
    expect(wb.evaluate("TOTAL", sh)).toBe(6.25);
  });
});

describe("csv", () => {
  it("parses quotes, commas and new lines", () => {
    expect(parseDelimitedText('a,"b, c","say ""hi"""\n1,"two\nlines",3', ",")).toEqual([["a", "b, c", 'say "hi"'], ["1", "two\nlines", "3"]]);
  });
  it("guesses the delimiter", () => {
    expect(sniffDelimiter("a;b;c\n1;2;3")).toBe(";");
    expect(sniffDelimiter("a\tb\n1\t2")).toBe("\t");
    expect(sniffDelimiter("a,b\n1,2")).toBe(",");
  });
  it("reads numbers, money and UK dates", () => {
    const wb = readDelimited("Date,Amount,Note\n25/12/2026,\"£1,234.50\",Gift\n01/01/2027,12%,\"A, B\"", "x.csv");
    const sh = wb.sheet;
    expect(wb.value(sh, 1, 1)).toBe(1234.5);
    expect(wb.value(sh, 2, 1)).toBeCloseTo(0.12);
    expect(wb.getCell(sh, 1, 0)?.s?.numFmt).toMatch(/dd\/mm\/yyyy/);
    expect(wb.value(sh, 2, 2)).toBe("A, B");
  });
  it("writes what the cells show, quoting where needed", () => {
    const wb = sample();
    const csv = writeDelimited(wb, wb.sheets[0], ",");
    expect(csv.split(/\r?\n/)[0]).toBe("Item,Price");
    expect(csv).toContain("£6.25");
  });
});

describe("AI answers", () => {
  it("finds a formula", () => {
    expect(extractFormula("Use this:\n```excel\n=SUMIF(A:A,\"North\",B:B)\n```\nIt adds…")).toBe('=SUMIF(A:A,"North",B:B)');
    expect(extractFormula("Try `=AVERAGE(B2:B9)` here")).toBe("=AVERAGE(B2:B9)");
  });
  it("finds a Markdown table", () => {
    expect(extractTable("| Name | Qty |\n|---|---:|\n| Tea | 2 |\n| **Cake** | 3 |\n\nDone.")).toEqual([["Name", "Qty"], ["Tea", "2"], ["Cake", "3"]]);
  });
});

describe("other workbook formats", async () => {
  const { convertFromXlsx, convertToXlsx } = await import("../src/renderer/io/convert");
  const { formatFromName, saveFormatFromName } = await import("../src/shared/formats");
  const toB64 = (s: string, enc: "base64" | "utf8") => (enc === "base64" ? s : Buffer.from(s, "utf8").toString("base64"));

  for (const format of ["ods", "xls", "xlsb", "fods", "xltx"] as const) {
    it(`saves and re-opens ${format} with values and sheets`, async () => {
      const out = await convertFromXlsx(await writeXlsx(sample()), format);
      const back = format === "xltx"
        ? await readXlsx(Uint8Array.from(Buffer.from(out.data, "base64")).buffer as ArrayBuffer, defaults)
        : await readXlsx(await convertToXlsx(toB64(out.data, out.encoding)), defaults);
      expect(back.sheets.map((s) => s.name)).toEqual(["Data", "Summary"]);
      const [sh, sum] = back.sheets;
      expect(back.value(sh, 1, 0)).toBe("Tea");
      expect(back.value(sh, 3, 1)).toBe(6.25);
      expect(back.value(sum, 0, 0)).toBe(12.5);
      // SheetJS's free edition writes .xls and .xlsb with results only; the others keep formulas.
      const keepsFormulas = format !== "xls" && format !== "xlsb";
      expect(back.getCell(sh, 3, 1)?.f).toBe(keepsFormulas ? "SUM(B2:B3)" : undefined);
      expect(back.getCell(sum, 0, 0)?.f).toBe(keepsFormulas ? "Data!B4*2" : undefined);
    });
  }

  it("marks .xltx as a template", async () => {
    const { default: JSZip } = await import("jszip");
    const out = await convertFromXlsx(await writeXlsx(sample()), "xltx");
    const zip = await JSZip.loadAsync(Buffer.from(out.data, "base64"));
    expect(await zip.file("[Content_Types].xml")!.async("string")).toContain("spreadsheetml.template.main+xml");
  });

  it("works out formats from names and file contents", () => {
    expect(formatFromName("Budget.XLS")).toBe("xls");
    expect(formatFromName("plan.ods")).toBe("ods");
    expect(formatFromName("Sales.numbers")).toBe("numbers");
    expect(formatFromName("old.xlsm")).toBe("xlsx");
    expect(formatFromName("notes.pdf")).toBeNull();
    expect(formatFromName("document", "0M8R4KGxGuEAAAA")).toBe("xls");
    expect(formatFromName("document", "UEsDBBQA")).toBe("xlsx");
    expect(saveFormatFromName("C:\\\\x\\\\Book1.ods")).toBe("ods");
    expect(saveFormatFromName("Book1.numbers")).toBeNull();
  });
});
