// The small pictures that icon-set conditional formatting shows beside values.
import type { IconSet } from "../engine/workbook";

export interface CellIcon {
  set: IconSet;
  /** 0 for the lowest band of values. */
  index: number;
}

export const ICON_SETS: { set: IconSet; label: string; count: number }[] = [
  { set: "3Arrows", label: "3 arrows", count: 3 },
  { set: "3TrafficLights1", label: "3 traffic lights", count: 3 },
  { set: "3Symbols2", label: "Tick, exclamation mark, cross", count: 3 },
  { set: "3Flags", label: "3 flags", count: 3 },
  { set: "4Arrows", label: "4 arrows", count: 4 },
  { set: "4Rating", label: "4 rating bars", count: 4 },
  { set: "5Arrows", label: "5 arrows", count: 5 },
  { set: "5Quarters", label: "5 quarters", count: 5 },
];

export const iconCount = (set: IconSet) => +set[0];

const RED = "#d13438", AMBER = "#e8a200", GREEN = "#2e9e5b", GREY = "#6b6b6b", PALE = "#cfcfcf";

type Shape = { fill?: string; stroke?: string; width?: number; path: string };

/** The icon as shapes in a 16 × 16 box, used for both the screen and print. */
export function iconShapes({ set, index }: CellIcon): Shape[] {
  const n = iconCount(set);
  const three = n === 3 ? [RED, AMBER, GREEN][index] : index === 0 ? RED : index === n - 1 ? GREEN : AMBER;
  switch (set) {
    case "3Arrows":
    case "4Arrows":
    case "5Arrows": {
      // Down, then turning up step by step.
      const angle = (180 * (n - 1 - index)) / (n - 1);
      const a = (angle * Math.PI) / 180;
      const pt = (x: number, y: number) => {
        const dx = x - 8, dy = y - 8;
        return `${(8 + dx * Math.cos(a) - dy * Math.sin(a)).toFixed(2)} ${(8 + dx * Math.sin(a) + dy * Math.cos(a)).toFixed(2)}`;
      };
      const p = [[8, 1.5], [14, 8], [10.4, 8], [10.4, 14.5], [5.6, 14.5], [5.6, 8], [2, 8]].map(([x, y]) => pt(x, y));
      return [{ fill: three, path: `M${p.join("L")}Z` }];
    }
    case "3TrafficLights1":
      return [{ fill: three, path: circle(8, 8, 6.5) }];
    case "3Symbols2":
      return [{ stroke: three, width: 2.6, path: index === 2 ? "M2.5 8.5L6.3 12.5L13.5 3.5" : index === 1 ? "M8 2L8 9.5M8 12.2L8 14.4" : "M3 3L13 13M13 3L3 13" }];
    case "3Flags":
      return [{ fill: three, path: "M4 2L14 5.5L4 9Z" }, { stroke: GREY, width: 1.5, path: "M3.5 1.5L3.5 15" }];
    case "4Rating":
      return [0, 1, 2, 3].map((i) => ({ fill: i <= index ? "#3f7fd0" : PALE, path: `M${1 + i * 3.7} ${11.5 - i * 3}L${3.9 + i * 3.7} ${11.5 - i * 3}L${3.9 + i * 3.7} 14.5L${1 + i * 3.7} 14.5Z` }));
    case "5Quarters": {
      const out: Shape[] = [{ fill: index === 4 ? GREY : "#ffffff", stroke: GREY, width: 1.2, path: circle(8, 8, 6.3) }];
      if (index > 0 && index < 4) {
        const end = [[14.3, 8], [8, 14.3], [1.7, 8]][index - 1];
        out.push({ fill: GREY, path: `M8 8L8 1.7A6.3 6.3 0 ${index > 2 ? 1 : 0} 1 ${end[0]} ${end[1]}Z` });
      }
      return out;
    }
  }
}

const circle = (x: number, y: number, r: number) => `M${x - r} ${y}A${r} ${r} 0 1 1 ${x + r} ${y}A${r} ${r} 0 1 1 ${x - r} ${y}Z`;

export function drawIcon(ctx: CanvasRenderingContext2D, icon: CellIcon, x: number, y: number, size: number) {
  ctx.save();
  ctx.translate(x, y);
  ctx.scale(size / 16, size / 16);
  ctx.lineCap = "round";
  for (const s of iconShapes(icon)) {
    const p = new Path2D(s.path);
    if (s.fill) {
      ctx.fillStyle = s.fill;
      ctx.fill(p);
    }
    if (s.stroke) {
      ctx.strokeStyle = s.stroke;
      ctx.lineWidth = s.width ?? 1;
      ctx.stroke(p);
    }
  }
  ctx.restore();
}

export function iconSvg(icon: CellIcon, size = 13): string {
  const shapes = iconShapes(icon).map((s) => `<path d="${s.path}" fill="${s.fill ?? "none"}"${s.stroke ? ` stroke="${s.stroke}" stroke-width="${s.width ?? 1}" stroke-linecap="round"` : ""}/>`);
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 16 16">${shapes.join("")}</svg>`;
}
