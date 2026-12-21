// Phone smoke test: serves the Android app's web build (dist-mobile) and drives it in a
// Pixel-sized touch browser: tap, type, long-press menu, selection handle, pinch zoom, ribbon, File menu.
// Run with: npm run test:mobile
import { chromium, devices } from "playwright";
import http from "node:http";
import { readFile } from "node:fs/promises";
import { mkdirSync } from "node:fs";
import path from "node:path";

const root = path.resolve("dist-mobile");
const out = path.resolve("test-output", "mobile");
mkdirSync(out, { recursive: true });
const TYPES = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".png": "image/png", ".svg": "image/svg+xml", ".woff2": "font/woff2" };
const server = http.createServer(async (req, res) => {
  const p = path.join(root, decodeURIComponent(new URL(req.url, "http://x").pathname).replace(/^\/+/, "") || "index.html");
  try {
    const body = await readFile(p.startsWith(root) ? p : root);
    res.writeHead(200, { "Content-Type": TYPES[path.extname(p)] ?? "application/octet-stream" });
    res.end(body);
  } catch {
    res.writeHead(404).end();
  }
});
await new Promise((r) => server.listen(0, "127.0.0.1", r));
const url = `http://127.0.0.1:${server.address().port}/index.html`;

// CHROMIUM_PATH lets the test use a browser that is already installed.
const browser = await chromium.launch(process.env.CHROMIUM_PATH ? { executablePath: process.env.CHROMIUM_PATH } : {});
const ctx = await browser.newContext({ ...devices["Pixel 7"] });
const page = await ctx.newPage();
const errors = [];
page.on("pageerror", (e) => errors.push(String(e)));
// Capacitor plugins without a web version (status bar, the app's own plugin) are expected to complain in a desktop browser.
page.on("console", (m) => { if (m.type() === "error" && !/not implemented|AsdNative|StatusBar|Failed to load resource/i.test(m.text())) errors.push(m.text()); });

const failures = [];
const check = (label, ok, detail = "") => {
  console.log(`${ok ? "PASS" : "FAIL"}  ${label}${detail ? `  (${detail})` : ""}`);
  if (!ok) failures.push(label);
};

await page.goto(url);
await page.waitForSelector(".grid-canvas");
await page.waitForTimeout(900);
const cdp = await ctx.newCDPSession(page);
const touch = (type, pts) => cdp.send("Input.dispatchTouchEvent", { type, touchPoints: pts.map(([x, y], id) => ({ x, y, id })) });
const S = (expr) => page.evaluate(expr);
const box = await page.locator("#grid-host").boundingBox();

check("Phone layout: app bar, ribbon at the bottom", await S(() => document.body.classList.contains("mobile") && !!document.querySelector(".mobile-bar") && document.querySelector(".ribbon").getBoundingClientRect().top > window.innerHeight / 2));

await page.touchscreen.tap(box.x + 120, box.y + 70);
await page.waitForTimeout(150);
check("Tap selects a cell", await S(() => JSON.stringify(window.asd.S.sel.active)) === '{"row":2,"col":1}');
check("Selecting doesn't open the keyboard", await S(() => document.activeElement?.getAttribute("inputmode") === "none"));
await page.touchscreen.tap(box.x + 120, box.y + 70);
await page.waitForTimeout(150);
check("Tapping the selected cell starts typing", await S(() => document.body.classList.contains("editing")));
await page.keyboard.type("=6*7");
await page.keyboard.press("Enter");
await page.waitForTimeout(150);
check("Formula entered", await S(() => window.asd.S.wb.value(window.asd.S.wb.sheet, 2, 1)) === 42);

const [cx, cy] = [box.x + 300, box.y + 300];
await touch("touchStart", [[cx, cy]]);
await page.waitForTimeout(700);
await touch("touchEnd", []);
await page.waitForTimeout(200);
check("Long-press opens the cell menu", (await page.locator(".popup").count()) === 1, await S(() => [...document.querySelectorAll(".popup")].map((p) => p.className).join()));
await page.screenshot({ path: path.join(out, "context-menu.png") });
await S(() => window.asd.handleBack());
check("Back closes the menu", (await page.locator(".popup").count()) === 0);

const hb = await page.locator(".sel-handle").boundingBox();
const [hx, hy] = [hb.x + hb.width / 2, hb.y + hb.height / 2];
await touch("touchStart", [[hx, hy]]);
for (let i = 1; i <= 4; i++) {
  await touch("touchMove", [[hx + i * 30, hy + i * 25]]);
  await page.waitForTimeout(30);
}
await touch("touchEnd", []);
const r = await S(() => window.asd.S.sel.ranges[0]);
check("Dragging the handle selects more cells", r.r2 > r.r1 && r.c2 > r.c1, JSON.stringify(r));

const [mx, my] = [box.x + 200, box.y + 250];
await touch("touchStart", [[mx - 50, my], [mx + 50, my]]);
for (let i = 1; i <= 4; i++) {
  await touch("touchMove", [[mx - 50 - i * 10, my], [mx + 50 + i * 10, my]]);
  await page.waitForTimeout(40);
}
await touch("touchEnd", []);
await page.waitForTimeout(100);
const zoom = await S(() => window.asd.S.zoom);
check("Pinch zooms", zoom > 1.3, String(zoom));

await page.locator(".rb-tab[data-tab=home]").tap();
check("Tapping the open ribbon tab folds it away", await S(() => document.body.classList.contains("ribbon-collapsed")));
await page.locator(".rb-tab[data-tab=insert]").tap();
check("Tapping a tab opens it again", await S(() => !document.body.classList.contains("ribbon-collapsed")));

await page.locator(".mobile-bar button[aria-label=File]").tap();
await page.waitForTimeout(300);
check("File menu opens", await S(() => document.body.classList.contains("show-backstage")));
await page.screenshot({ path: path.join(out, "file-menu.png") });
await S(() => window.asd.handleBack());
await page.locator(".mobile-bar button[aria-label='AI Assistant']").tap();
await page.waitForTimeout(200);
const pane = await page.locator("#ai-pane").boundingBox();
check("AI assistant fills the screen", !!pane && pane.width >= 400, JSON.stringify(pane));
await S(() => window.asd.handleBack());
await page.screenshot({ path: path.join(out, "sheet.png") });

await S(() => {
  const { S: st, ops } = window.asd;
  st.wb.transact("t", () => {
    const sh = st.wb.addSheet("Phone");
    [["Region", "Sales", "Status"], ["North", 10, null], ["South", 20, null], ["North", 5, null]].forEach((l, r) => l.forEach((v, c) => st.wb.setContent(sh, r, c, v)));
    sh.validations.push({ id: "v1", range: "C2:C4", type: "list", op: "between", a: "Open,Done", allowBlank: true, strict: "stop" });
    sh.sparklines.push({ id: "s1", type: "column", cell: "D2", range: "B2:B4", color: "#107c41" });
    st.wb.active = st.wb.sheets.indexOf(sh);
  });
  void ops;
  st.zoom = 1;
  st.sel = { active: { row: 1, col: 2 }, ranges: [{ r1: 1, c1: 2, r2: 1, c2: 2 }] };
  st.refresh();
});
await page.waitForTimeout(200);
await S(() => window.asd.run("data.pick"));
await page.waitForTimeout(100);
await page.screenshot({ path: path.join(out, "dropdown.png") });
await page.locator(".pick-list .popup-item", { hasText: "Done" }).tap();
check("Drop-down list works by touch", (await S(() => window.asd.S.wb.value(window.asd.S.wb.sheet, 1, 2))) === "Done");
await S(() => { window.asd.S.sel = { active: { row: 1, col: 0 }, ranges: [{ r1: 1, c1: 0, r2: 1, c2: 0 }] }; window.asd.run("ins.pivot"); });
await page.waitForSelector("#pivot-pane.open");
await page.waitForTimeout(200);
await page.screenshot({ path: path.join(out, "pivot-pane.png") });
await S(() => window.asd.handleBack());
await page.waitForTimeout(200);
check("Back closes the pivot pane and shows the table", (await page.locator(".tool-pane.open").count()) === 0 && (await S(() => window.asd.S.wb.value(window.asd.S.wb.sheet, 5, 1))) === 35);
await page.screenshot({ path: path.join(out, "pivot-table.png") });

check("No errors in the console", errors.length === 0, errors.join(" | "));
await browser.close();
server.close();
if (failures.length) {
  console.error(`\n${failures.length} check(s) failed`);
  process.exit(1);
}
console.log("\nAll phone checks passed. Screenshots in test-output/mobile.");
