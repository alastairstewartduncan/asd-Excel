// Shared application state for the renderer.
import type { AppSettings, BookFormat, SaveFormat } from "../shared/types";
import type { Range, CellRef } from "./engine/address";
import { Workbook } from "./engine/workbook";

export interface CurrentFile {
  path: string | null;
  name: string;
  /** The file's own format (some can be opened but not saved, like Numbers). */
  format: SaveFormat | BookFormat;
  /** The person chose to keep saving in a format that drops formatting, so don't ask again. */
  keepFormat?: boolean;
  /** Things in the file that the app can't keep. Saving over it asks first. */
  lost?: string[];
}

export interface Selection {
  /** The active cell (where typing goes). */
  active: CellRef;
  /** Selected ranges; the last one contains the active cell. */
  ranges: Range[];
}

export const S = {
  wb: new Workbook(),
  settings: null as unknown as AppSettings,
  file: { path: null, name: "Book1", format: "xlsx" } as CurrentFile,
  dirty: false,
  zoom: 1,
  sel: { active: { row: 0, col: 0 }, ranges: [{ r1: 0, c1: 0, r2: 0, c2: 0 }] } as Selection,
  /** Range marked by Copy or Cut (shown with a dashed border). */
  clip: null as null | { sheetId: string; range: Range; cut: boolean },
  untitledCounter: 1,
  showFormulas: false,
  showHeadings: true,
  showFormulaBar: true,
  /** Called whenever anything that the UI reflects changes. */
  refresh: () => {},
  /** Redraws the grid only. */
  redraw: () => {},
};

export function docKey() {
  return S.file.path ?? `untitled:${S.file.name}`;
}

export function authorName() {
  return S.settings.authorName || "Author";
}

/** The current (last) selected range. */
export function curRange(): Range {
  return S.sel.ranges[S.sel.ranges.length - 1];
}
