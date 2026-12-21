// Touch gestures for the grid on phones:
//  - swipe scrolls (the grid's own scrolling), pinch zooms
//  - tap selects; tap the selected cell again, or double-tap, to type in it
//  - long-press opens the cell menu (cut, copy, paste, insert, sort…)
//  - drag the round handle at the corner of the selection to select more cells
//  - drag in the row and column headings to select rows or columns, or drag a heading's edge to resize
// Taps and heading drags reuse the grid's mouse handling by sending it the equivalent mouse events.
import { S, curRange } from "../state";
import { normRange } from "../engine/address";
import { h } from "../ui/dom";
import { setZoom } from "../commands";
import { cellRect, getView, gridHooks, hitSlop, hitTest, hostEl, redraw, scrollerEl, type View } from "./grid";
import { extendTo } from "./select";
import { isEditing } from "./editor";

const TAP_MOVE = 10;
const LONG_PRESS_MS = 520;
const DOUBLE_TAP_MS = 380;

type Gesture =
  | { mode: "tap"; x: number; y: number; start: number; moved: boolean }
  | { mode: "pressed" }
  | { mode: "pinch"; d0: number; z0: number; cx: number; cy: number }
  | { mode: "mouse" }
  | { mode: "handle" };

export function initTouch() {
  const sc = scrollerEl();
  const host = hostEl();
  hitSlop.edge = 10;

  let g: Gesture | null = null;
  let pressTimer: number | undefined;
  let lastTap = { at: 0, row: -1, col: -1 };

  const mouse = (type: "mousedown" | "mousemove" | "mouseup", x: number, y: number, detail = 1) => {
    const ev = new MouseEvent(type, { bubbles: true, cancelable: true, clientX: x, clientY: y, detail, button: 0, buttons: type === "mouseup" ? 0 : 1 });
    (type === "mousedown" ? sc : window).dispatchEvent(ev);
  };

  // Android also fires its own contextmenu on a long press; the long-press handler below replaces it.
  host.addEventListener("contextmenu", (e) => {
    if (e.target !== sc && !sc.contains(e.target as Node)) return; // charts keep their own menu
    e.preventDefault();
    e.stopPropagation();
  }, true);

  sc.addEventListener("touchstart", (e) => {
    clearTimeout(pressTimer);
    if (e.touches.length === 2) {
      // Pinch to zoom.
      e.preventDefault();
      const [a, b] = [e.touches[0], e.touches[1]];
      g = { mode: "pinch", d0: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY), z0: S.zoom, cx: (a.clientX + b.clientX) / 2, cy: (a.clientY + b.clientY) / 2 };
      return;
    }
    if (e.touches.length > 2) return;
    const t = e.touches[0];
    const hit = hitTest(t.clientX, t.clientY);
    if (hit.area === "col" || hit.area === "row") {
      // Headings: drag to select rows/columns, or drag an edge to resize, like a mouse.
      e.preventDefault();
      g = { mode: "mouse" };
      mouse("mousedown", t.clientX, t.clientY);
      return;
    }
    g = { mode: "tap", x: t.clientX, y: t.clientY, start: Date.now(), moved: false };
    pressTimer = window.setTimeout(() => {
      if (g?.mode !== "tap" || g.moved) return;
      const { x, y } = g;
      g = { mode: "pressed" };
      navigator.vibrate?.(12);
      gridHooks.contextMenu(new MouseEvent("contextmenu", { clientX: x, clientY: y }), hitTest(x, y));
    }, LONG_PRESS_MS);
  }, { passive: false });

  let zoomFrame = 0;
  sc.addEventListener("touchmove", (e) => {
    if (!g) return;
    if (g.mode === "pinch" && e.touches.length >= 2) {
      e.preventDefault();
      const [a, b] = [e.touches[0], e.touches[1]];
      const d = Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY);
      const target = Math.round(Math.min(4, Math.max(0.25, (g.z0 * d) / g.d0)) * 100) / 100;
      cancelAnimationFrame(zoomFrame);
      zoomFrame = requestAnimationFrame(() => {
        if (Math.abs(target - S.zoom) >= 0.02) setZoom(target);
      });
    } else if (g.mode === "mouse") {
      e.preventDefault();
      const t = e.touches[0];
      mouse("mousemove", t.clientX, t.clientY);
    } else if (g.mode === "tap") {
      const t = e.touches[0];
      if (Math.hypot(t.clientX - g.x, t.clientY - g.y) > TAP_MOVE) {
        g.moved = true;
        clearTimeout(pressTimer);
      }
    }
  }, { passive: false });

  const end = (e: TouchEvent) => {
    clearTimeout(pressTimer);
    const cur = g;
    if (!cur || e.touches.length) return;
    g = null;
    if (cur.mode === "mouse") {
      e.preventDefault();
      const t = e.changedTouches[0];
      mouse("mouseup", t.clientX, t.clientY);
    } else if (cur.mode === "pressed") {
      e.preventDefault();
    } else if (cur.mode === "tap" && !cur.moved && e.type === "touchend") {
      // A tap: handled here, so the browser's own (delayed) mouse events are suppressed.
      e.preventDefault();
      tap(cur.x, cur.y);
    }
  };
  sc.addEventListener("touchend", end, { passive: false });
  sc.addEventListener("touchcancel", end, { passive: false });

  function tap(x: number, y: number) {
    const hit = hitTest(x, y);
    const now = Date.now();
    let detail = 1;
    if (hit.area === "cell" && !isEditing()) {
      const sel = S.sel.ranges.length === 1 ? normRange(curRange()) : null;
      const onlyThisCell = sel && S.sel.active.row === hit.row && S.sel.active.col === hit.col && (sel.r1 === sel.r2 && sel.c1 === sel.c2 || !!S.wb.mergeAt(S.wb.sheet, hit.row, hit.col));
      const doubleTap = now - lastTap.at < DOUBLE_TAP_MS && lastTap.row === hit.row && lastTap.col === hit.col;
      // Tapping the cell that's already selected starts typing in it.
      if (doubleTap || onlyThisCell) detail = 2;
    }
    lastTap = detail === 2 ? { at: 0, row: -1, col: -1 } : { at: now, row: hit.row, col: hit.col };
    mouse("mousedown", x, y, detail);
    mouse("mouseup", x, y, detail);
  }

  // ----- selection handle -----
  const handle = h("div", { class: "sel-handle", "aria-hidden": "true" });
  host.append(handle);
  let anchorHidden = true;
  const placeHandle = (v: View) => {
    const r = normRange(curRange());
    const whole = r.r1 === 0 && r.r2 >= 1048575 || r.c1 === 0 && r.c2 >= 16383;
    if (whole || S.sel.ranges.length > 1 || isEditing()) return hide();
    const c = cellRect(r.r2, r.c2);
    const x = c.x + c.w, y = c.y + c.h;
    if (x < v.hdrW || y < v.hdrH || x > v.width || y > v.height) return hide();
    handle.style.transform = `translate(${x}px, ${y}px)`;
    if (anchorHidden) {
      handle.style.display = "block";
      anchorHidden = false;
    }
  };
  const hide = () => {
    if (!anchorHidden) {
      handle.style.display = "none";
      anchorHidden = true;
    }
  };
  const prev = gridHooks.afterDraw;
  gridHooks.afterDraw = (v) => {
    prev(v);
    placeHandle(v);
  };

  let edgeTimer: number | undefined;
  let lastPt = { x: 0, y: 0 };
  const dragTo = (x: number, y: number) => {
    lastPt = { x, y };
    const hit = hitTest(x, y);
    if (hit.area === "cell") extendTo(hit.row, hit.col);
  };
  handle.addEventListener("touchstart", (e) => {
    e.preventDefault();
    e.stopPropagation();
    g = { mode: "handle" };
    lastPt = { x: e.touches[0].clientX, y: e.touches[0].clientY };
    // Scroll when the finger is held near the edge of the grid.
    edgeTimer = window.setInterval(() => {
      const r = host.getBoundingClientRect();
      const v = getView();
      let dx = 0, dy = 0;
      if (lastPt.x > r.right - 24) dx = 24;
      else if (lastPt.x < r.left + v.hdrW + 8 && v.scrollX > 0) dx = -24;
      if (lastPt.y > r.bottom - 24) dy = 24;
      else if (lastPt.y < r.top + v.hdrH + 8 && v.scrollY > 0) dy = -24;
      if (dx || dy) {
        sc.scrollLeft += dx;
        sc.scrollTop += dy;
        dragTo(lastPt.x, lastPt.y);
      }
    }, 60);
  }, { passive: false });
  handle.addEventListener("touchmove", (e) => {
    e.preventDefault();
    e.stopPropagation();
    dragTo(e.touches[0].clientX, e.touches[0].clientY);
  }, { passive: false });
  const handleEnd = (e: TouchEvent) => {
    e.preventDefault();
    e.stopPropagation();
    clearInterval(edgeTimer);
    g = null;
    redraw();
  };
  handle.addEventListener("touchend", handleEnd, { passive: false });
  handle.addEventListener("touchcancel", handleEnd, { passive: false });
}
