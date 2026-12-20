// Zoom to selection: fits the selected range into the visible grid.
import { normRange } from "../engine/address";
import { S, curRange } from "../state";
import { getView, scrollToCell } from "../grid/grid";
import { setZoom } from "../commands";

export function zoomToSelection() {
  const r = normRange(curRange());
  const v = getView();
  const sh = S.wb.sheet;
  let w = 0;
  let hgt = 0;
  for (let c = r.c1; c <= Math.min(r.c2, r.c1 + 500); c++) if (!sh.hiddenCols.has(c)) w += sh.colWidths.get(c) ?? sh.defaultColWidth;
  for (let row = r.r1; row <= Math.min(r.r2, r.r1 + 2000); row++) if (!sh.hiddenRows.has(row)) hgt += sh.rowHeights.get(row) ?? sh.defaultRowHeight;
  const availW = v.width - v.hdrW - 24;
  const availH = v.height - v.hdrH - 24;
  const z = Math.max(0.1, Math.min(4, availW / Math.max(1, w), availH / Math.max(1, hgt)));
  setZoom(Math.floor(z * 20) / 20);
  setTimeout(() => scrollToCell(r.r1, r.c1), 30);
}
