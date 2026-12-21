// Every spreadsheet file type the app opens or saves, shared by Windows and Android.
// Excel (.xlsx) is read and written by the app's own code and keeps everything; the other
// workbook types go through SheetJS (src/renderer/io/convert.ts).

/** Types the app can open. */
export type BookFormat = "xlsx" | "xltx" | "xlsb" | "xls" | "ods" | "fods" | "numbers" | "xml" | "slk" | "dif" | "dbf" | "csv" | "tsv";
/** Types the app can save or export (PDF is handled separately). */
export type SaveFormat = "xlsx" | "xltx" | "xlsb" | "xls" | "ods" | "fods" | "csv" | "tsv" | "html";

export interface FormatInfo {
  id: BookFormat | "html";
  /** Name shown in file pickers and menus. */
  label: string;
  /** File extensions, the one used for saving first. */
  ext: string[];
  /** MIME types (used by Android's file picker and "Open with"). */
  mime: string[];
  /** Read as text (UTF-8) rather than as bytes. */
  text: boolean;
  canOpen: boolean;
  canSave: boolean;
  /** Keeps cell formatting, charts, notes and the rest when saved. */
  keepsEverything: boolean;
  /** Saves formulas (rather than only their results). */
  keepsFormulas?: boolean;
  /** One line for the Export page. */
  description: string;
}

export const FORMATS: FormatInfo[] = [
  { id: "xlsx", label: "Excel Workbook", ext: ["xlsx", "xlsm"], mime: ["application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "application/vnd.ms-excel.sheet.macroEnabled.12"], text: false, canOpen: true, canSave: true, keepsEverything: true,
    description: "The standard format. Opens in Microsoft Excel, Google Sheets, Numbers and LibreOffice." },
  { id: "xltx", label: "Excel Template", ext: ["xltx", "xltm"], mime: ["application/vnd.openxmlformats-officedocument.spreadsheetml.template", "application/vnd.ms-excel.template.macroEnabled.12"], text: false, canOpen: true, canSave: true, keepsEverything: true,
    description: "A starting point: opening it gives a new, untitled copy." },
  { id: "xlsb", label: "Excel Binary Workbook", ext: ["xlsb"], mime: ["application/vnd.ms-excel.sheet.binary.macroEnabled.12"], text: false, canOpen: true, canSave: true, keepsEverything: false,
    description: "Excel's compact binary format. Keeps values; formulas are saved as their results." },
  { id: "xls", label: "Excel 97-2003 Workbook", ext: ["xls", "xlt"], mime: ["application/vnd.ms-excel"], text: false, canOpen: true, canSave: true, keepsEverything: false,
    description: "For Excel 2003 and older. Keeps values; formulas are saved as their results." },
  { id: "ods", keepsFormulas: true, label: "OpenDocument Spreadsheet", ext: ["ods", "ots"], mime: ["application/vnd.oasis.opendocument.spreadsheet", "application/vnd.oasis.opendocument.spreadsheet-template"], text: false, canOpen: true, canSave: true, keepsEverything: false,
    description: "For LibreOffice, OpenOffice and Google Sheets. Keeps values and formulas." },
  { id: "fods", keepsFormulas: true, label: "Flat OpenDocument Spreadsheet", ext: ["fods"], mime: ["application/vnd.oasis.opendocument.spreadsheet-flat-xml"], text: false, canOpen: true, canSave: true, keepsEverything: false,
    description: "OpenDocument as a single XML file. Keeps values and formulas." },
  { id: "numbers", label: "Apple Numbers", ext: ["numbers"], mime: ["application/vnd.apple.numbers", "application/x-iwork-numbers-sffnumbers"], text: false, canOpen: true, canSave: false, keepsEverything: false, description: "" },
  { id: "xml", label: "XML Spreadsheet 2003", ext: ["xml"], mime: ["application/xml", "text/xml"], text: false, canOpen: true, canSave: false, keepsEverything: false, description: "" },
  { id: "slk", label: "SYLK", ext: ["slk", "sylk"], mime: ["application/x-sylk"], text: false, canOpen: true, canSave: false, keepsEverything: false, description: "" },
  { id: "dif", label: "Data Interchange Format", ext: ["dif"], mime: ["application/x-dif"], text: false, canOpen: true, canSave: false, keepsEverything: false, description: "" },
  { id: "dbf", label: "dBASE", ext: ["dbf"], mime: ["application/dbase", "application/x-dbase", "application/dbf"], text: false, canOpen: true, canSave: false, keepsEverything: false, description: "" },
  { id: "csv", label: "CSV (comma separated)", ext: ["csv"], mime: ["text/csv", "text/comma-separated-values"], text: true, canOpen: true, canSave: true, keepsEverything: false,
    description: "The current sheet's values, for importing into other programs." },
  { id: "tsv", label: "Text (tab separated)", ext: ["tsv", "tab", "txt"], mime: ["text/tab-separated-values", "text/plain"], text: true, canOpen: true, canSave: true, keepsEverything: false,
    description: "The current sheet's values separated by tabs." },
  { id: "html", label: "Web Page", ext: ["html", "htm"], mime: ["text/html"], text: true, canOpen: false, canSave: true, keepsEverything: false,
    description: "The current sheet as a formatted table, for publishing or emailing." },
];

export function formatInfo(id: string): FormatInfo {
  return FORMATS.find((f) => f.id === id) ?? FORMATS[0];
}

/** Formats in Save As, Excel first. */
export const SAVE_FORMATS = FORMATS.filter((f) => f.canSave).map((f) => f.id as SaveFormat);

/** Every extension the app opens, without dots. */
export const OPEN_EXTENSIONS = FORMATS.filter((f) => f.canOpen).flatMap((f) => f.ext);

/** Picks the format from a file name; without a known extension, sniffs the first bytes (base64) instead. */
export function formatFromName(name: string, base64?: string): BookFormat | null {
  const ext = name.toLowerCase().match(/\.([a-z0-9]+)$/)?.[1];
  const known = ext ? FORMATS.find((f) => f.canOpen && f.ext.includes(ext)) : undefined;
  if (known) return known.id as BookFormat;
  if (!base64) return null;
  // Zip (xlsx, ods, numbers) and the old Office container (xls) have signatures; anything else is treated as text.
  if (base64.startsWith("UEsDB")) return "xlsx";
  if (base64.startsWith("0M8R4KGx")) return "xls";
  return "csv";
}

/** The format a saved file of this name is, if the app writes it. */
export function saveFormatFromName(name: string): SaveFormat | null {
  const ext = name.toLowerCase().match(/\.([a-z0-9]+)$/)?.[1];
  const f = ext ? FORMATS.find((x) => x.canSave && x.ext.includes(ext)) : undefined;
  return f ? (f.id as SaveFormat) : null;
}

export function saveExt(format: SaveFormat) {
  return formatInfo(format).ext[0];
}
