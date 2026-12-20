// Ready-made workbooks for File ▸ New.
import { parseAddr, parseRange } from "../engine/address";
import type { CellStyle, Sheet, Workbook } from "../engine/workbook";
import { uid } from "../engine/workbook";

export interface Template {
  id: string;
  name: string;
  description: string;
  icon: string;
  color: string;
  build: (wb: Workbook) => void;
}

const GBP = '"£"#,##0.00';
const GBP_NEG = '"£"#,##0.00;[Red]-"£"#,##0.00';
const DATE = "dd/mm/yyyy";

function put(wb: Workbook, sh: Sheet, ref: string, v: string | number | boolean | null, s?: CellStyle) {
  const a = parseAddr(ref)!;
  if (typeof v === "string" && v.startsWith("=")) wb.setContent(sh, a.row, a.col, null, v.slice(1));
  else wb.setContent(sh, a.row, a.col, v);
  if (s) wb.styleRange(sh, { r1: a.row, c1: a.col, r2: a.row, c2: a.col }, (cur) => ({ ...cur, ...s }));
  // Taller rows for big text.
  if (s?.size && s.size > 12) sh.rowHeights.set(a.row, Math.max(sh.rowHeights.get(a.row) ?? 0, Math.round(s.size * 1.75)));
}

function style(wb: Workbook, sh: Sheet, range: string, s: CellStyle) {
  wb.styleRange(sh, parseRange(range)!, (cur) => ({ ...cur, ...s }));
}

function widths(sh: Sheet, w: number[]) {
  w.forEach((px, i) => sh.colWidths.set(i, px));
}

function rows(wb: Workbook, sh: Sheet, startRow: number, data: (string | number | null)[][]) {
  data.forEach((r, i) => r.forEach((v, c) => {
    if (v === null) return;
    if (typeof v === "string" && v.startsWith("=")) wb.setContent(sh, startRow + i, c, null, v.slice(1));
    else wb.setContent(sh, startRow + i, c, v);
  }));
}

const thin = { style: "thin" as const, color: "#bfbfbf" };
const header = (fill: string): CellStyle => ({ bold: true, color: "#ffffff", fill, border: { bottom: thin } });
const title: CellStyle = { bold: true, size: 20, color: "#107c41" };

export const TEMPLATES: Template[] = [
  {
    id: "blank",
    name: "Blank workbook",
    description: "Start from an empty sheet.",
    icon: "Sheet",
    color: "#107c41",
    build: () => {},
  },
  {
    id: "budget",
    name: "Monthly budget",
    description: "Income, spending and what's left, with a chart.",
    icon: "Wallet",
    color: "#0f766e",
    build: (wb) => {
      const sh = wb.sheet;
      sh.name = "Budget";
      widths(sh, [180, 110, 110, 110]);
      put(wb, sh, "A1", "Monthly Budget", title);
      put(wb, sh, "A3", "Income", header("#0f766e"));
      put(wb, sh, "B3", "Planned", header("#0f766e"));
      put(wb, sh, "C3", "Actual", header("#0f766e"));
      put(wb, sh, "D3", "Difference", header("#0f766e"));
      rows(wb, sh, 3, [
        ["Salary", 2800, 2800, "=C4-B4"],
        ["Other income", 150, 210, "=C5-B5"],
        ["Total income", "=SUM(B4:B5)", "=SUM(C4:C5)", "=C6-B6"],
      ]);
      style(wb, sh, "A6:D6", { bold: true, border: { top: thin } });
      put(wb, sh, "A8", "Spending", header("#b45309"));
      put(wb, sh, "B8", "Planned", header("#b45309"));
      put(wb, sh, "C8", "Actual", header("#b45309"));
      put(wb, sh, "D8", "Difference", header("#b45309"));
      const cats: [string, number, number][] = [
        ["Rent / mortgage", 950, 950], ["Council tax", 160, 160], ["Energy", 140, 162], ["Water", 38, 38], ["Broadband & phone", 55, 55],
        ["Food shopping", 380, 412], ["Transport", 150, 128], ["Insurance", 45, 45], ["Eating out", 90, 134], ["Savings", 300, 300], ["Other", 100, 76],
      ];
      rows(wb, sh, 8, cats.map(([n, p, a], i) => [n, p, a, `=B${9 + i}-C${9 + i}`]));
      const last = 8 + cats.length;
      put(wb, sh, `A${last + 1}`, "Total spending", { bold: true, border: { top: thin } });
      put(wb, sh, `B${last + 1}`, `=SUM(B9:B${last})`, { bold: true, border: { top: thin } });
      put(wb, sh, `C${last + 1}`, `=SUM(C9:C${last})`, { bold: true, border: { top: thin } });
      put(wb, sh, `D${last + 1}`, `=B${last + 1}-C${last + 1}`, { bold: true, border: { top: thin } });
      put(wb, sh, `A${last + 3}`, "Left over", { bold: true, size: 14 });
      put(wb, sh, `C${last + 3}`, `=C6-C${last + 1}`, { bold: true, size: 14, color: "#107c41" });
      style(wb, sh, `B4:D${last + 3}`, { numFmt: GBP_NEG });
      sh.freeze = { rows: 3, cols: 0 };
      // The chart reads names and actuals from a hidden two-column helper range.
      wb.setContent(sh, 7, 7, "Category");
      wb.setContent(sh, 7, 8, "Actual");
      for (let i = 0; i < cats.length; i++) {
        wb.setContent(sh, 8 + i, 7, null, `A${9 + i}`);
        wb.setContent(sh, 8 + i, 8, null, `C${9 + i}`);
      }
      sh.charts.push({ id: uid("ch"), type: "doughnut", range: `H8:I${last}`, title: "Actual spending", x: 520, y: 40, w: 400, h: 300, legend: true, seriesInColumns: true });
      sh.hiddenCols.add(7);
      sh.hiddenCols.add(8);
    },
  },
  {
    id: "invoice",
    name: "Invoice",
    description: "A simple invoice that adds up lines and VAT.",
    icon: "ReceiptText",
    color: "#1d4ed8",
    build: (wb) => {
      const sh = wb.sheet;
      sh.name = "Invoice";
      sh.showGrid = false;
      widths(sh, [300, 70, 100, 110]);
      put(wb, sh, "A1", "INVOICE", { bold: true, size: 26, color: "#1d4ed8" });
      put(wb, sh, "A3", "Your Company Ltd", { bold: true });
      rows(wb, sh, 3, [["1 High Street"], ["Town, AB1 2CD"], ["hello@example.co.uk"]]);
      put(wb, sh, "C3", "Invoice no.", { bold: true });
      put(wb, sh, "D3", "INV-0001");
      put(wb, sh, "C4", "Date", { bold: true });
      put(wb, sh, "D4", "=TODAY()", { numFmt: DATE, align: "right" });
      put(wb, sh, "C5", "Due", { bold: true });
      put(wb, sh, "D5", "=D4+30", { numFmt: DATE, align: "right" });
      put(wb, sh, "A8", "Bill to", { bold: true, color: "#1d4ed8" });
      rows(wb, sh, 8, [["Customer name"], ["Address line"], ["Town, Postcode"]]);
      const hd = header("#1d4ed8");
      put(wb, sh, "A13", "Description", hd);
      put(wb, sh, "B13", "Qty", { ...hd, align: "right" });
      put(wb, sh, "C13", "Unit price", { ...hd, align: "right" });
      put(wb, sh, "D13", "Amount", { ...hd, align: "right" });
      rows(wb, sh, 13, [
        ["Consulting (hours)", 6, 85], ["Design work", 1, 450], ["Travel", 1, 42.5], [null], [null], [null],
      ]);
      for (let r = 14; r <= 19; r++) put(wb, sh, `D${r}`, `=IF(B${r}="","",B${r}*C${r})`);
      style(wb, sh, "A14:D19", { border: { bottom: thin } });
      style(wb, sh, "C14:D23", { numFmt: GBP });
      put(wb, sh, "C21", "Subtotal", { bold: true });
      put(wb, sh, "D21", "=SUM(D14:D19)");
      put(wb, sh, "C22", "VAT 20%", { bold: true });
      put(wb, sh, "D22", "=ROUND(D21*0.2,2)");
      put(wb, sh, "C23", "Total", { bold: true, size: 13 });
      put(wb, sh, "D23", "=D21+D22", { bold: true, size: 13, border: { top: { style: "thin" }, bottom: { style: "double" } } });
      put(wb, sh, "A26", "Thank you for your business. Please pay within 30 days to: Sort code 00-00-00, Account 12345678.", { italic: true, color: "#666666" });
    },
  },
  {
    id: "expenses",
    name: "Expenses tracker",
    description: "Log spending by date and category, with totals.",
    icon: "Receipt",
    color: "#7c3aed",
    build: (wb) => {
      const sh = wb.sheet;
      sh.name = "Expenses";
      widths(sh, [90, 220, 120, 100, 110]);
      put(wb, sh, "A1", "Expenses", title);
      const hd = header("#7c3aed");
      ["Date", "Description", "Category", "Amount", "Paid by"].forEach((t, i) => put(wb, sh, `${"ABCDE"[i]}3`, t, hd));
      const today = Math.floor(Date.now() / 86400000) + 25569;
      rows(wb, sh, 3, [
        [today - 12, "Train to London", "Travel", 64.2, "Card"],
        [today - 10, "Client lunch", "Meals", 38.5, "Card"],
        [today - 7, "Printer ink", "Office", 24.99, "Cash"],
        [today - 4, "Hotel", "Travel", 119, "Card"],
        [today - 1, "Taxi", "Travel", 18.4, "Cash"],
      ]);
      style(wb, sh, "A4:A40", { numFmt: DATE });
      style(wb, sh, "D4:D40", { numFmt: GBP });
      sh.filter = { range: parseRange("A3:E8")!, hidden: {} };
      sh.freeze = { rows: 3, cols: 0 };
      put(wb, sh, "G3", "Category", header("#4c1d95"));
      put(wb, sh, "H3", "Total", header("#4c1d95"));
      ["Travel", "Meals", "Office", "Other"].forEach((c, i) => {
        put(wb, sh, `G${4 + i}`, c);
        put(wb, sh, `H${4 + i}`, `=SUMIF($C$4:$C$500,G${4 + i},$D$4:$D$500)`, { numFmt: GBP });
      });
      put(wb, sh, "G8", "Total", { bold: true, border: { top: thin } });
      put(wb, sh, "H8", "=SUM(H4:H7)", { bold: true, numFmt: GBP, border: { top: thin } });
      sh.colWidths.set(6, 100);
      sh.colWidths.set(7, 100);
      sh.charts.push({ id: uid("ch"), type: "pie", range: "G3:H7", title: "By category", x: 630, y: 180, w: 360, h: 260, legend: true, seriesInColumns: true });
    },
  },
  {
    id: "todo",
    name: "To-do list",
    description: "Tasks with due dates, priority and status.",
    icon: "ListChecks",
    color: "#c2410c",
    build: (wb) => {
      const sh = wb.sheet;
      sh.name = "To-do";
      widths(sh, [36, 280, 100, 90, 110]);
      put(wb, sh, "A1", "To-do List", { ...title, color: "#c2410c" });
      const hd = header("#c2410c");
      ["#", "Task", "Due", "Priority", "Status"].forEach((t, i) => put(wb, sh, `${"ABCDE"[i]}3`, t, hd));
      const today = Math.floor(Date.now() / 86400000) + 25569;
      rows(wb, sh, 3, [
        ["=ROW()-3", "Book car service", today + 2, "High", "Not started"],
        ["=ROW()-3", "Renew home insurance", today + 9, "Medium", "In progress"],
        ["=ROW()-3", "Send birthday card", today + 4, "Low", "Done"],
        ["=ROW()-3", "File expenses", today - 1, "High", "Not started"],
      ]);
      style(wb, sh, "C4:C60", { numFmt: "ddd d mmm" });
      sh.cond.push({ id: uid("cf"), range: "E4:E60", type: "text", op: "contains", a: "Done", style: { fill: "#c6efce", color: "#006100" } });
      sh.cond.push({ id: uid("cf"), range: "D4:D60", type: "text", op: "contains", a: "High", style: { color: "#c00000", bold: true } });
      sh.cond.push({ id: uid("cf"), range: "C4:C60", type: "cell", op: "lt", a: "=TODAY()", style: { color: "#c00000" } });
      put(wb, sh, "G3", "Done", { bold: true });
      put(wb, sh, "H3", '=COUNTIF(E4:E60,"Done")&" of "&COUNTA(B4:B60)');
      sh.filter = { range: parseRange("A3:E7")!, hidden: {} };
      sh.freeze = { rows: 3, cols: 0 };
    },
  },
  {
    id: "loan",
    name: "Loan calculator",
    description: "Monthly repayments and a full repayment schedule.",
    icon: "Landmark",
    color: "#0369a1",
    build: (wb) => {
      const sh = wb.sheet;
      sh.name = "Loan";
      widths(sh, [160, 110, 110, 110, 120]);
      put(wb, sh, "A1", "Loan Calculator", { ...title, color: "#0369a1" });
      rows(wb, sh, 2, [["Loan amount", 15000], ["Interest rate (APR)", 0.069], ["Term (years)", 5], ["Monthly payment", "=PMT(B4/12,B5*12,-B3)"], ["Total repaid", "=B6*B5*12"], ["Total interest", "=B7-B3"]]);
      style(wb, sh, "A3:A8", { bold: true });
      style(wb, sh, "B3:B3", { numFmt: GBP, fill: "#e0f2fe" });
      style(wb, sh, "B4:B4", { numFmt: "0.00%", fill: "#e0f2fe" });
      style(wb, sh, "B5:B5", { fill: "#e0f2fe" });
      style(wb, sh, "B6:B8", { numFmt: GBP, bold: true });
      const hd = header("#0369a1");
      ["Month", "Payment", "Interest", "Principal", "Balance"].forEach((t, i) => put(wb, sh, `${"ABCDE"[i]}10`, t, hd));
      for (let m = 1; m <= 60; m++) {
        const r = 10 + m;
        const prev = m === 1 ? "$B$3" : `E${r - 1}`;
        rows(wb, sh, r - 1, [[
          `=IF(${m}<=$B$5*12,${m},"")`,
          `=IF(A${r}="","",$B$6)`,
          `=IF(A${r}="","",${prev}*$B$4/12)`,
          `=IF(A${r}="","",B${r}-C${r})`,
          `=IF(A${r}="","",${prev}-D${r})`,
        ]]);
      }
      style(wb, sh, "B11:E70", { numFmt: GBP });
      sh.freeze = { rows: 10, cols: 0 };
    },
  },
  {
    id: "timesheet",
    name: "Weekly timesheet",
    description: "Start, finish and break times with total hours.",
    icon: "Clock",
    color: "#be123c",
    build: (wb) => {
      const sh = wb.sheet;
      sh.name = "Timesheet";
      widths(sh, [110, 90, 80, 80, 80, 90]);
      put(wb, sh, "A1", "Weekly Timesheet", { ...title, color: "#be123c" });
      put(wb, sh, "A2", "Name:");
      put(wb, sh, "B2", "Your name", { bold: true });
      const hd = header("#be123c");
      ["Day", "Date", "Start", "Finish", "Break", "Hours"].forEach((t, i) => put(wb, sh, `${"ABCDEF"[i]}4`, t, hd));
      const now = new Date();
      const monday = Math.floor(Date.now() / 86400000) + 25569 - ((now.getDay() + 6) % 7);
      ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"].forEach((d, i) => {
        const r = 5 + i;
        const work = i < 5;
        rows(wb, sh, r - 1, [[d, monday + i, work ? 9 / 24 : null, work ? 17.5 / 24 : null, work ? 0.5 / 24 : null, `=IF(C${r}="","",(D${r}-C${r}-E${r})*24)`]]);
      });
      style(wb, sh, "B5:B11", { numFmt: "dd/mm" });
      style(wb, sh, "C5:E11", { numFmt: "hh:mm" });
      style(wb, sh, "F5:F12", { numFmt: "0.00" });
      put(wb, sh, "E12", "Total", { bold: true });
      put(wb, sh, "F12", "=SUM(F5:F11)", { bold: true, border: { top: thin } });
      put(wb, sh, "E13", "Rate", { bold: true });
      put(wb, sh, "F13", 14.5, { numFmt: GBP });
      put(wb, sh, "E14", "Pay", { bold: true });
      put(wb, sh, "F14", "=F12*F13", { numFmt: GBP, bold: true, color: "#be123c" });
    },
  },
];
