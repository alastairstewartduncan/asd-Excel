// End-to-end smoke test: launches the built app, types data and formulas, formats, charts,
// saves .xlsx/.csv/.pdf, re-opens the workbook and takes screenshots.
import { _electron as electron } from "playwright";
import { mkdirSync, statSync, existsSync, rmSync, readFileSync } from "node:fs";
import path from "node:path";

const out = path.resolve("test-output");
rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });
const userData = path.join(out, "userdata");

const app = await electron.launch({
  args: [".", "--no-sandbox", `--user-data-dir=${userData}`],
  env: { ...process.env, ASD_E2E_DIR: out, ELECTRON_DISABLE_SECURITY_WARNINGS: "1" },
});
const win = await app.firstWindow();
const errors = [];
win.on("pageerror", (e) => errors.push(String(e)));
win.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
await win.setViewportSize({ width: 1500, height: 950 });
await win.waitForSelector(".grid-canvas");
await win.waitForTimeout(700);
await win.keyboard.press("Escape");

const failures = [];
const check = (label, ok, detail = "") => {
  console.log(`${ok ? "PASS" : "FAIL"}  ${label}${detail ? `  (${detail})` : ""}`);
  if (!ok) failures.push(label);
};
const val = (a1) => win.evaluate((ref) => {
  const { S } = window.asd;
  const m = /^([A-Z]+)(\d+)$/.exec(ref);
  const col = [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const v = S.wb.value(S.wb.sheet, +m[2] - 1, col);
  return v && typeof v === "object" ? v.code : v;
}, a1);

// Type a small table with the keyboard: Tab across, Enter down.
const rows = [
  ["Month", "Sales", "Costs"],
  ["January", "1200", "800"],
  ["February", "1350.5", "820"],
  ["March", "980", "760"],
  ["April", "1500", "900"],
];
for (const r of rows) {
  for (let i = 0; i < r.length; i++) {
    await win.keyboard.type(r[i]);
    await win.keyboard.press(i < r.length - 1 ? "Tab" : "Enter");
  }
}
check("Typing goes into cells and Enter returns to column A", (await val("A2")) === "January" && (await val("C5")) === 900);

await win.keyboard.type("Total");
await win.keyboard.press("Tab");
await win.keyboard.type("=SUM(B2:B5");
await win.keyboard.press("Tab");
await win.keyboard.type("=sum(c2:c5)");
await win.keyboard.press("Enter");
check("Formulas calculate (and missing bracket is closed)", (await val("B6")) === 5030.5 && (await val("C6")) === 3280, `B6=${await val("B6")}`);

// Profit column with fill down via Ctrl+D.
await win.evaluate(() => window.asd.S.sel = { active: { row: 0, col: 3 }, ranges: [{ r1: 0, c1: 3, r2: 0, c2: 3 }] });
await win.keyboard.type("Profit");
await win.keyboard.press("Enter");
await win.keyboard.type("=B2-C2");
await win.keyboard.press("Enter");
await win.evaluate(() => { window.asd.S.sel = { active: { row: 1, col: 3 }, ranges: [{ r1: 1, c1: 3, r2: 5, c2: 3 }] }; window.asd.S.refresh(); });
await win.keyboard.press("Control+d");
check("Fill down adjusts references", (await val("D6")) === 1750.5, `D6=${await val("D6")}`);

// Bold header and currency format through the ribbon.
await win.evaluate(() => { window.asd.S.sel = { active: { row: 0, col: 0 }, ranges: [{ r1: 0, c1: 0, r2: 0, c2: 3 }] }; window.asd.S.refresh(); });
await win.click('[data-cmd="fmt.bold"]');
await win.evaluate(() => { window.asd.S.sel = { active: { row: 1, col: 1 }, ranges: [{ r1: 1, c1: 1, r2: 5, c2: 3 }] }; window.asd.S.refresh(); });
await win.keyboard.press("Control+Shift+$");
const fmt = await win.evaluate(() => window.asd.S.wb.getCell(window.asd.S.wb.sheet, 2, 1)?.s?.numFmt);
check("Currency format applied", /£/.test(fmt ?? ""), fmt);
const bold = await win.evaluate(() => !!window.asd.S.wb.getCell(window.asd.S.wb.sheet, 0, 2)?.s?.bold);
check("Bold from the ribbon", bold);

// Undo / redo.
await win.keyboard.press("Control+z");
const undone = await win.evaluate(() => window.asd.S.wb.getCell(window.asd.S.wb.sheet, 2, 1)?.s?.numFmt);
await win.keyboard.press("Control+y");
check("Undo and redo", !undone);

// Chart from the data.
await win.evaluate(() => { window.asd.S.sel = { active: { row: 0, col: 0 }, ranges: [{ r1: 0, c1: 0, r2: 4, c2: 2 }] }; window.asd.S.refresh(); });
await win.evaluate(() => window.asd.run("ins.chart.column"));
await win.waitForTimeout(300);
check("Chart inserted", (await win.locator(".chart-box svg rect").count()) > 5);

// Second sheet with a cross-sheet formula.
await win.evaluate(() => window.asd.run("sheet.insert"));
await win.waitForTimeout(100);
await win.keyboard.type("=Sheet1!B6*2");
await win.keyboard.press("Enter");
check("Cross-sheet formula", (await val("A1")) === 10061);
await win.evaluate(() => window.asd.book.activateSheet(0));
await win.evaluate(() => { window.asd.S.sel = { active: { row: 7, col: 0 }, ranges: [{ r1: 7, c1: 0, r2: 7, c2: 0 }] }; window.asd.S.refresh(); });
await win.waitForTimeout(200);
await win.screenshot({ path: path.join(out, "main.png") });

// Dialogs and panes for screenshots.
await win.keyboard.press("Control+1");
await win.waitForTimeout(200);
await win.screenshot({ path: path.join(out, "format-cells.png") });
await win.keyboard.press("Escape");
await win.click('[data-tab="formulas"]');
await win.waitForTimeout(100);
await win.screenshot({ path: path.join(out, "formulas-tab.png") });
await win.click('[data-tab="home"]');
await win.keyboard.press("Control+Shift+A");
await win.waitForTimeout(300);
await win.screenshot({ path: path.join(out, "ai-pane.png") });
await win.keyboard.press("Control+Shift+A");

// Save as .xlsx (E2E mode saves into test-output without a dialog).
await win.keyboard.press("Control+s");
await win.waitForTimeout(1500);
const xlsx = path.join(out, "Book1.xlsx");
check("Saved Book1.xlsx", existsSync(xlsx) && statSync(xlsx).size > 4000, existsSync(xlsx) ? `${statSync(xlsx).size} bytes` : "missing");

await win.evaluate(() => window.asd.run("file.export.csv"));
await win.waitForTimeout(800);
const csvFile = ["Book1.csv", "Book1 - Sheet1.csv"].map((f) => path.join(out, f)).find(existsSync);
check("Exported CSV", !!csvFile && /January/.test(readFileSync(csvFile, "utf8")));

await win.evaluate(() => window.asd.book.exportPdf());
await win.waitForTimeout(2500);
const pdf = path.join(out, "Book1.pdf");
check("Exported PDF", existsSync(pdf) && statSync(pdf).size > 3000);

// Re-open the saved workbook and check values, formulas, formats and the chart survived.
await win.evaluate((p) => window.asd.book.openWorkbook(p), xlsx);
await win.waitForTimeout(1500);
const reopened = await win.evaluate(() => {
  const { S } = window.asd;
  const sh = S.wb.sheets[0];
  return { sheets: S.wb.sheets.length, f: S.wb.getCell(sh, 5, 1)?.f, v: S.wb.value(sh, 5, 1), fmt: S.wb.getCell(sh, 2, 1)?.s?.numFmt, bold: S.wb.getCell(sh, 0, 0)?.s?.bold, charts: sh.charts.length };
});
check("Re-opened workbook keeps formulas, formats and chart", reopened.sheets === 2 && reopened.f === "SUM(B2:B5)" && reopened.v === 5030.5 && /£/.test(reopened.fmt ?? "") && reopened.bold && reopened.charts === 1, JSON.stringify(reopened));

// Other formats: export OpenDocument and Excel 97-2003, then open them again.
await win.evaluate(() => window.asd.run("file.export.ods"));
await win.evaluate(() => window.asd.run("file.export.xls"));
await win.waitForTimeout(1500);
const ods = path.join(out, "Book1.ods");
const xls = path.join(out, "Book1.xls");
check("Exported ODS and XLS", existsSync(ods) && existsSync(xls) && statSync(ods).size > 1000 && statSync(xls).size > 1000);
for (const [file, wantFormula] of [[ods, true], [xls, false]]) {
  await win.evaluate((p) => window.asd.book.openWorkbook(p), file);
  await win.waitForTimeout(1200);
  const r = await win.evaluate(() => {
    const { S } = window.asd;
    const sh = S.wb.sheets[0];
    return { name: S.file.name, sheets: S.wb.sheets.length, f: S.wb.getCell(sh, 5, 1)?.f, v: S.wb.value(sh, 5, 1) };
  });
  check(`Opened ${path.basename(file)}`, r.sheets === 2 && r.v === 5030.5 && (!wantFormula || r.f === "SUM(B2:B5)"), JSON.stringify(r));
}

// Templates and backstage.
await win.click(".file-tab");
await win.waitForTimeout(300);
await win.screenshot({ path: path.join(out, "backstage.png") });
await win.locator(".tpl-card", { hasText: "Monthly budget" }).click();
await win.waitForTimeout(800);
const leftOver = await win.evaluate(() => {
  const { S } = window.asd;
  const sh = S.wb.sheet;
  for (const [k, c] of sh.cells) if (c.f && /^C6-C/.test(c.f)) return S.wb.value(sh, Math.floor(k / 16384), k % 16384);
  return null;
});
check("Budget template calculates", typeof leftOver === "number", String(leftOver));
await win.screenshot({ path: path.join(out, "template-budget.png") });

// Filter menu on the expenses template.
await win.click(".file-tab");
await win.waitForTimeout(200);
await win.locator(".tpl-card", { hasText: "Expenses tracker" }).click();
await win.waitForTimeout(800);
await win.screenshot({ path: path.join(out, "template-expenses.png") });

// ---------- pivot tables, data rules, sparklines, Goal Seek, Workbook Check, hidden sheets ----------
const select = (r1, c1, r2 = r1, c2 = c1) => win.evaluate(([a, b, c, d]) => {
  const { S } = window.asd;
  S.sel = { active: { row: a, col: b }, ranges: [{ r1: a, c1: b, r2: c, c2: d }] };
  S.refresh();
  document.getElementById("grid-input").focus();
}, [r1, c1, r2, c2]);
const cmd = (id) => win.evaluate((x) => { window.asd.run(x); }, id);
await win.evaluate(() => {
  const { S, book } = window.asd;
  const wb = book.blankWorkbook();
  wb.transact("setup", () => {
    const sh = wb.sheets[0];
    wb.renameSheet(sh, "Sales");
    [["Region", "Product", "Jan", "Feb", "Mar", "Status"], ["North", "Tea", 120, 135, 150, ""], ["South", "Tea", 90, 70, 65, ""], ["North", "Cake", 60, 80, 75, ""], ["South", "Cake", 45, 50, 90, ""], ["West", "Tea", 30, 20, 45, ""]]
      .forEach((l, r) => l.forEach((v, c) => wb.setContent(sh, r, c, v === "" ? null : v)));
  });
  book.loadWorkbook(wb, { path: null, name: "Features", format: "xlsx" });
  void S;
});
// Drop-down list, made in the dialog and picked with the keyboard.
await select(1, 5, 5, 5);
await cmd("data.dropdown");
await win.locator(".overlay textarea").fill("Open\nWaiting\nDone");
await win.locator(".overlay button", { hasText: "OK" }).click();
await select(1, 5);
await win.waitForTimeout(200);
await win.keyboard.press("Alt+ArrowDown");
await win.waitForSelector(".pick-menu");
await win.screenshot({ path: path.join(out, "dropdown.png") });
await win.keyboard.press("ArrowDown");
await win.keyboard.press("Enter");
check("Picking from a drop-down list", (await val("F2")) === "Waiting", String(await val("F2")));
await select(2, 5);
await win.keyboard.type("Nonsense");
await win.keyboard.press("Enter");
await win.waitForTimeout(300);
const refused = await win.locator(".overlay").count();
await win.locator(".overlay button").last().click();
await win.keyboard.press("Escape");
check("An entry that isn't on the list is refused", refused === 1 && (await val("F3")) === null);
await win.waitForTimeout(200);
// Sparklines.
await select(1, 2, 5, 4);
await cmd("ins.spark.line");
await win.locator(".overlay .input").nth(1).fill("G2:G6");
await win.locator(".overlay button", { hasText: "Insert" }).click();
check("Sparklines go in", (await win.evaluate(() => window.asd.S.wb.sheet.sparklines.length)) === 5);
await win.waitForTimeout(200);
await win.screenshot({ path: path.join(out, "sparklines.png") });
// Pivot table with the pane.
await select(2, 1);
await cmd("ins.pivot");
await win.waitForSelector("#pivot-pane.open");
await win.locator("#pivot-pane select[aria-label='Column field']").selectOption({ label: "Product" });
await win.waitForTimeout(300);
const pivot = () => win.evaluate(() => { const { S } = window.asd; return [2, 3, 4, 5, 6].map((r) => [0, 1, 2, 3].map((c) => S.wb.value(S.wb.sheet, r, c))); });
const p1 = await pivot();
check("Pivot table with a field across the top", JSON.stringify(p1.at(-1)) === '["Total",165,260,425]', JSON.stringify(p1));
await win.screenshot({ path: path.join(out, "pivot.png") });
await win.evaluate(() => { const { S } = window.asd; S.wb.transact("t", () => ["East", "Tea", 1, 1, 1000].forEach((v, c) => S.wb.setContent(S.wb.sheets[0], 6, c, v))); });
await win.waitForTimeout(200);
check("The pivot table keeps up with new rows", (await val("D8")) === 1425, String(await val("D8")));
// Hide and unhide.
await win.evaluate(() => window.asd.book.hideSheet(1));
await win.waitForTimeout(200);
check("Hidden sheets leave the tabs", (await win.locator(".sheet-tab:visible").count()) === 1);
await cmd("sheet.unhide");
await win.locator(".overlay button", { hasText: "Unhide" }).last().click();
await win.waitForTimeout(200);
check("Unhide brings them back", (await win.locator(".sheet-tab:visible").count()) === 2);
// Goal Seek.
await win.evaluate(() => { const { S, book } = window.asd; book.activateSheet(0); S.wb.transact("t", () => { S.wb.setContent(S.wb.sheet, 9, 0, 10); S.wb.setContent(S.wb.sheet, 9, 1, null, "A10*12"); }); });
await select(9, 1);
await cmd("data.goalSeek");
await win.waitForTimeout(200);
await win.locator(".overlay .input").nth(1).fill("600");
await win.locator(".overlay .input").nth(2).fill("A10");
await win.locator(".overlay button", { hasText: "Find it" }).click();
check("Goal Seek changes the input", (await val("A10")) === 50, String(await val("A10")));
// Workbook Check.
await win.evaluate(() => { const { S } = window.asd; S.wb.transact("t", () => { S.wb.setContent(S.wb.sheet, 1, 2, "120"); S.wb.setContent(S.wb.sheet, 2, 0, "South "); S.wb.setContent(S.wb.sheet, 12, 0, null, "1/0"); }); });
await win.click(".rb-tab[data-tab=insert]");
await win.screenshot({ path: path.join(out, "ribbon-insert.png"), clip: { x: 0, y: 0, width: 1500, height: 170 } });
await win.click(".rb-tab[data-tab=data]");
await win.screenshot({ path: path.join(out, "ribbon-data.png"), clip: { x: 0, y: 0, width: 1500, height: 170 } });
await win.click(".rb-tab[data-tab=formulas]");
await win.screenshot({ path: path.join(out, "ribbon-formulas.png"), clip: { x: 0, y: 0, width: 1500, height: 170 } });
await win.click(".rb-tab[data-tab=home]");
await cmd("data.check");
await win.waitForSelector("#check-pane.open .check-group");
await win.waitForTimeout(200);
await win.screenshot({ path: path.join(out, "check.png") });
await win.click("#check-fix-all");
check("Workbook Check fixes what it can", (await val("C2")) === 120 && (await val("A3")) === "South" && (await win.locator("#check-pane .check-group").count()) === 1);
await win.locator("#check-pane .pane-head button").click();
// A file with things the app can't keep isn't saved over without asking.
await win.evaluate((dir) => { const { S } = window.asd; S.file = { path: `${dir}/original.xlsx`, name: "original.xlsx", format: "xlsx", lost: ["Macros", "Pictures"] }; window.asd.book.saveWorkbook(); }, out);
await win.waitForSelector(".overlay");
await win.screenshot({ path: path.join(out, "lost.png") });
await win.locator(".overlay button", { hasText: "Cancel" }).click();
await win.waitForTimeout(300);
check("Saving over a file that would lose things asks first", !existsSync(path.join(out, "original.xlsx")));

await win.evaluate(() => { document.body.classList.add("dark"); window.asd.S.settings.darkMode = true; window.asd.S.refresh(); });
await win.waitForTimeout(300);
await win.screenshot({ path: path.join(out, "dark.png") });

const realErrors = errors.filter((e) => !/Autofill|DevTools|ERR_FILE_NOT_FOUND|net::/.test(e));
check("No errors in the console", realErrors.length === 0, realErrors.slice(0, 3).join(" | "));
await app.close();
console.log(failures.length ? `\n${failures.length} check(s) failed` : "\nAll checks passed");
process.exit(failures.length ? 1 : 0);
