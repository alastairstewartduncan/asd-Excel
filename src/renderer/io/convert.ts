// Other spreadsheet formats (Excel 97-2003, Excel binary, OpenDocument, Numbers and more), through SheetJS.
// They are converted to and from .xlsx, which the app's own code reads and writes, so the rest of the
// app only ever deals with one format. SheetJS's free edition carries values, formulas, number formats,
// merged cells, column widths and sheet names across, but not fonts, colours or borders.
import JSZip from "jszip";
import type { BookFormat, SaveFormat } from "../../shared/formats";

// Loaded only when one of these formats is used.
const sheetjs = () => import("xlsx");

const READ_OPTS = { cellFormula: true, cellNF: true, cellDates: false, cellStyles: true } as const;

/** Any workbook SheetJS can read (base64 bytes) → .xlsx bytes for readXlsx. */
export async function convertToXlsx(base64: string): Promise<ArrayBuffer> {
  const X = await sheetjs();
  const wb = X.read(base64, { type: "base64", ...READ_OPTS });
  if (!wb.SheetNames.length) throw new Error("The file has no sheets.");
  const out = X.write(wb, { bookType: "xlsx", type: "array", compression: true, cellStyles: true }) as ArrayBuffer;
  return out;
}

const BOOK_TYPE: Partial<Record<SaveFormat, "xlsb" | "biff8" | "ods" | "fods">> = { xlsb: "xlsb", xls: "biff8", ods: "ods", fods: "fods" };

/** .xlsx bytes from writeXlsx → another workbook format. */
export async function convertFromXlsx(xlsx: Uint8Array, format: SaveFormat): Promise<{ data: string; encoding: "base64" | "utf8" }> {
  if (format === "xltx") return { data: await xlsxToTemplate(xlsx), encoding: "base64" };
  const bookType = BOOK_TYPE[format];
  if (!bookType) throw new Error(`Can't save in ${format} format.`);
  const X = await sheetjs();
  const wb = X.read(xlsx, { type: "array", ...READ_OPTS });
  return quietly(() => bookType === "fods"
    ? { data: X.write(wb, { bookType, type: "string" }) as string, encoding: "utf8" as const }
    : { data: X.write(wb, { bookType, type: "base64", compression: true }) as string, encoding: "base64" as const });
}

/** OpenDocument can't hold number formats with a colour per section (like "[Red]-£0.00"); SheetJS keeps the
 *  first section and logs a console error each time, which is expected here rather than a fault. */
function quietly<T>(fn: () => T): T {
  const original = console.error;
  console.error = (...args: unknown[]) => {
    if (typeof args[0] === "string" && args[0].startsWith("Unsupported ODS Style Map")) return;
    original(...args);
  };
  try {
    return fn();
  } finally {
    console.error = original;
  }
}

/** An Excel template is an .xlsx whose main part is marked as a template. */
async function xlsxToTemplate(xlsx: Uint8Array): Promise<string> {
  const zip = await JSZip.loadAsync(xlsx);
  const ct = await zip.file("[Content_Types].xml")!.async("string");
  zip.file("[Content_Types].xml", ct.replace("spreadsheetml.sheet.main+xml", "spreadsheetml.template.main+xml"));
  return zip.generateAsync({ type: "base64", compression: "DEFLATE" });
}

/** Formats the app's own .xlsx reader opens directly. */
export function isNativeXlsx(format: BookFormat) {
  return format === "xlsx" || format === "xltx";
}
