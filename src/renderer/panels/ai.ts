// The AI Assistant pane: write and explain formulas, analyse, create and clean data, suggest charts.
import { showPane } from "./pane";
import { marked } from "marked";
import { providerById } from "../../shared/providers";
import { addr, normRange, rangeAddr, type Range } from "../engine/address";
import { formatValue, parseInput } from "../engine/format";
import { isErr } from "../engine/values";
import type { ChartType } from "../engine/workbook";
import { S, curRange } from "../state";
import * as ops from "../ops";
import { h, icon, toast } from "../ui/dom";
import { currentRegion, selectRange } from "../grid/select";

const SYSTEM = `You are the assistant built into "A.S.D Excel", a spreadsheet app that works like Microsoft Excel.
Use British English and UK conventions (dates as dd/mm/yyyy, £ for money) unless the data clearly uses others.
Formulas use Excel syntax with commas between arguments, e.g. =SUMIFS(C2:C50,A2:A50,"North").
Supported functions include SUM, AVERAGE, COUNT(A/IF/IFS), SUMIF(S), AVERAGEIF(S), MIN/MAX(IFS), IF, IFS, IFERROR, AND, OR, NOT, XOR, SWITCH,
VLOOKUP, HLOOKUP, XLOOKUP, INDEX, MATCH, XMATCH, CHOOSE, FILTER, SORT, UNIQUE, SEQUENCE, TRANSPOSE, OFFSET, INDIRECT, ROUND(UP/DOWN), INT, MOD, ABS,
SUMPRODUCT, RANK, MEDIAN, MODE, STDEV, VAR, PERCENTILE, QUARTILE, LARGE, SMALL, TEXT, LEFT, RIGHT, MID, LEN, FIND, SEARCH, SUBSTITUTE, TRIM, UPPER, LOWER, PROPER,
CONCAT, TEXTJOIN, TEXTBEFORE, TEXTAFTER, VALUE, DATE, TODAY, NOW, YEAR, MONTH, DAY, WEEKDAY, EOMONTH, EDATE, DATEDIF, NETWORKDAYS, WORKDAY, PMT, FV, PV, NPV, IRR, RATE, NPER,
LET, LAMBDA, MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY, GROUPBY, PIVOTBY, SORTBY, TAKE, DROP, CHOOSECOLS, CHOOSEROWS, VSTACK, HSTACK, TOCOL, TOROW, WRAPROWS, WRAPCOLS, TEXTSPLIT, SUBTOTAL, AGGREGATE, TRIMRANGE, REGEXTEST, REGEXEXTRACT, REGEXREPLACE.
Formulas that give several results spill into the cells below and to the right.
Do not add a preamble or closing remark.`;

type Mode = "formula" | "table" | "replace" | "answer" | "chart";

let panel: HTMLElement;
let output: HTMLElement;
let outputActions: HTMLElement;
let status: HTMLElement;
let input: HTMLTextAreaElement;
let ctxLabel: HTMLElement;
let currentId: string | null = null;
let buffer = "";
let mode: Mode = "answer";
/** Where the result goes: the active cell for formulas/new tables, the source range for cleaned data. */
let target: { sheetId: string; range: Range } | null = null;

const MAX_ROWS_SENT = 250;
const MAX_COLS_SENT = 30;

/** The data the AI works on: the selection, or the table around the active cell. */
function dataContext(): { range: Range; text: string } | null {
  const sel = normRange(curRange());
  const single = sel.r1 === sel.r2 && sel.c1 === sel.c2;
  let r: Range | null = single ? currentRegion(sel.r1, sel.c1) : ops.selectedRanges()[0];
  // On an empty cell outside any table, use everything on the sheet.
  if (!r || (single && r.r1 === r.r2 && r.c1 === r.c2 && S.wb.value(S.wb.sheet, r.r1, r.c1) === null)) r = S.wb.contentRange(S.wb.sheet);
  if (!r) return null;
  const sh = S.wb.sheet;
  const r2 = Math.min(r.r2, r.r1 + MAX_ROWS_SENT - 1);
  const c2 = Math.min(r.c2, r.c1 + MAX_COLS_SENT - 1);
  const lines: string[] = [];
  for (let row = r.r1; row <= r2; row++) {
    const cells: string[] = [];
    for (let col = r.c1; col <= c2; col++) {
      const v = S.wb.value(sh, row, col);
      const c = S.wb.getCell(sh, row, col);
      const shown = v === null ? "" : isErr(v) ? v.code : formatValue(v, c?.s?.numFmt).text;
      cells.push(c?.f ? `${shown} [=${c.f}]` : shown);
    }
    lines.push(`${row + 1}\t${cells.join("\t")}`);
  }
  const header = `Sheet "${sh.name}", range ${rangeAddr({ r1: r.r1, c1: r.c1, r2, c2 })}. First column is the row number; columns are ${Array.from({ length: c2 - r.c1 + 1 }, (_, i) => addr(0, r!.c1 + i).replace(/\d+/, "")).join(", ")}.${r2 < r.r2 ? ` (Only the first ${MAX_ROWS_SENT} rows are shown; the data continues to row ${r.r2 + 1}.)` : ""}`;
  return { range: r, text: `${header}\n${lines.join("\n")}` };
}

export function buildAiPanel(): HTMLElement {
  input = h("textarea", { class: "ai-input", rows: 3, placeholder: "Ask about your data, or describe a formula or table…\ne.g. “Total sales for the North region”" }) as HTMLTextAreaElement;
  input.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
      e.preventDefault();
      runPrompt();
    }
  });
  output = h("div", { class: "ai-output" });
  status = h("div", { class: "ai-status" });
  outputActions = h("div", { class: "ai-out-actions hidden" });
  ctxLabel = h("div", { class: "ai-hint muted small" });

  panel = h("aside", { class: "side-pane", id: "ai-pane" },
    h("div", { class: "pane-head" }, icon("Sparkles", 16), h("span", {}, "AI Assistant"), h("span", { class: "flex" }),
      h("button", { class: "icon-btn", title: "AI settings", onclick: () => import("../dialogs").then((m) => m.showOptions("ai")) }, icon("Settings", 15)),
      h("button", { class: "icon-btn", title: "Close", onclick: () => toggleAiPane(false) }, icon("X", 15))),
    h("div", { class: "pane-body" },
      h("div", { class: "ai-provider", id: "ai-provider" }),
      ctxLabel,
      h("div", { class: "ai-actions" },
        chip("SquareFunction", "Write a formula", () => formulaHelper()),
        chip("MessageCircleQuestion", "Explain formula", () => explainFormula()),
        chip("ChartSpline", "Analyse data", () => analyseData()),
        chip("Lightbulb", "Key insights", () => insights()),
        chip("Brush", "Clean up data", () => cleanData()),
        chip("ChartPie", "Suggest a chart", () => suggestChart()),
        chip("TableProperties", "Create a table", () => { input.value = "Create a table of "; input.focus(); mode = "table"; })),
      h("div", { class: "ai-prompt" }, input,
        h("div", { class: "ai-prompt-row" },
          h("span", { class: "muted small" }, "Ctrl+Enter to send"),
          h("button", { class: "btn", id: "ai-stop", onclick: () => stop(), style: "display:none" }, icon("Square", 13), " Stop"),
          h("button", { class: "btn primary", onclick: () => runPrompt() }, icon("Sparkles", 14), " Ask"))),
      status, output, outputActions));

  window.api.onAiEvent((e) => {
    if (e.id !== currentId) return;
    if (e.type === "text") {
      buffer += e.text;
      renderOutput();
    } else if (e.type === "done") {
      finish();
      if (!buffer) status.textContent = "No answer came back. Try rephrasing.";
    } else if (e.type === "error") {
      finish();
      status.innerHTML = "";
      status.append(h("div", { class: "ai-error" }, icon("Info", 14), " ", e.message));
    }
  });
  return panel;
}

function chip(ic: string, label: string, run: () => void) {
  return h("button", { class: "chip", onclick: run }, icon(ic, 14), label);
}

export function updateProviderBadge() {
  const el = document.getElementById("ai-provider");
  if (!el) return;
  const ai = S.settings.ai;
  const p = providerById(ai.provider);
  const model = ai.models[p.id] || p.defaultModel;
  const label = p.suggested.find((m) => m.id === model)?.label ?? model;
  const missing = p.needsKey && !ai.keys[p.id] ? " — add an API key" : !model ? " — choose a model" : "";
  el.textContent = `${p.label.replace(/ \(.*\)$/, "")}: ${label || "no model"}${missing}`;
  el.title = "Click to change the AI provider or model";
  el.onclick = () => import("../dialogs").then((m) => m.showOptions("ai"));
}

/** Called when the selection changes, to show what the AI will look at. */
export function updateAiContext() {
  if (!ctxLabel || !document.body.classList.contains("show-ai")) return;
  const c = dataContext();
  ctxLabel.textContent = c ? `Working with ${S.wb.sheet.name}!${rangeAddr(c.range)}. Select cells to change this.` : "The sheet is empty: ask the AI to create a table.";
}

export function toggleAiPane(show?: boolean) {
  const on = show ?? !document.body.classList.contains("show-ai");
  if (on) showPane(null);
  document.body.classList.toggle("show-ai", on);
  if (on) {
    updateProviderBadge();
    updateAiContext();
    setTimeout(() => input.focus(), 50);
  }
  S.refresh();
}

function renderOutput() {
  output.innerHTML = marked.parse(buffer, { async: false }) as string;
  output.scrollTop = output.scrollHeight;
}

function clearOutput() {
  buffer = "";
  output.innerHTML = "";
  outputActions.classList.add("hidden");
  outputActions.innerHTML = "";
  status.textContent = "";
}

function start(prompt: string, m: Mode, tgt: Range | null) {
  stop();
  clearOutput();
  toggleAiPane(true);
  mode = m;
  target = tgt ? { sheetId: S.wb.sheet.id, range: tgt } : null;
  currentId = crypto.randomUUID();
  status.innerHTML = "";
  status.append(h("span", { class: "spinner" }), " Thinking…");
  (document.getElementById("ai-stop") as HTMLElement).style.display = "";
  window.api.aiStart({ id: currentId, system: SYSTEM, prompt });
}

function finish() {
  (document.getElementById("ai-stop") as HTMLElement).style.display = "none";
  status.textContent = "";
  currentId = null;
  if (buffer) showActions();
}

function stop() {
  if (currentId) window.api.aiCancel(currentId);
  if (currentId) finish();
}

// ---------- reading results ----------

/** The first formula in the answer (in a code block, or a line starting with "="). */
export function extractFormula(text: string): string | null {
  const block = /```[a-z]*\s*\n?\s*(=[^\n`]+)/i.exec(text);
  if (block) return block[1].trim();
  const inline = /`(=[^`\n]+)`/.exec(text);
  if (inline) return inline[1].trim();
  const line = text.split("\n").map((l) => l.trim()).find((l) => l.startsWith("="));
  return line ?? null;
}

/** The first table in the answer, from Markdown pipes or a CSV/TSV code block. */
export function extractTable(text: string): string[][] | null {
  const lines = text.split("\n");
  const rows: string[][] = [];
  let inTable = false;
  for (const raw of lines) {
    const l = raw.trim();
    if (l.startsWith("|") && l.endsWith("|") && l.length > 1) {
      inTable = true;
      if (/^\|[\s:|-]+\|$/.test(l)) continue; // separator row
      rows.push(l.slice(1, -1).split("|").map((c) => c.trim().replace(/\\\|/g, "|").replace(/^\*\*(.*)\*\*$/, "$1")));
    } else if (inTable) break;
  }
  if (rows.length) return rows;
  const code = /```(?:csv|tsv|text)?\s*\n([\s\S]*?)```/i.exec(text);
  if (code && /[,\t]/.test(code[1])) {
    const body = code[1].trim();
    const delim = body.includes("\t") ? "\t" : ",";
    return ops.parseDelimited(body, delim);
  }
  return null;
}

function showActions() {
  outputActions.innerHTML = "";
  const formula = mode === "formula" || mode === "answer" ? extractFormula(buffer) : null;
  const table = mode === "table" || mode === "replace" || mode === "answer" ? extractTable(buffer) : null;
  const a = target?.range ?? normRange(curRange());
  if (formula) {
    outputActions.append(h("button", { class: "btn primary", onclick: () => insertFormula(formula) }, icon("CornerDownLeft", 14), ` Insert in ${addr(S.sel.active.row, S.sel.active.col)}`));
  }
  if (table && mode === "replace" && target) {
    outputActions.append(h("button", { class: "btn primary", onclick: () => insertTable(table, target!.range, true) }, icon("Replace", 14), ` Replace ${rangeAddr(target.range)}`));
  }
  if (table) {
    outputActions.append(h("button", { class: mode === "replace" ? "btn" : "btn primary", onclick: () => insertTable(table, null, false) }, icon("TableProperties", 14), " Insert table at selection"));
  }
  if (mode === "chart") {
    const spec = parseChartSpec(buffer);
    if (spec) outputActions.append(h("button", { class: "btn primary", onclick: () => import("../features/charts").then((m) => { m.insertChart(spec.type, { range: spec.range ?? rangeAddr(a), title: spec.title }); clearOutput(); }) }, icon("ChartColumn", 14), ` Insert ${spec.type} chart`));
  }
  outputActions.append(
    h("button", { class: "btn", title: "Copy", onclick: () => { navigator.clipboard.writeText(formula ?? buffer); toast("Copied"); } }, icon("Copy", 14)),
    h("button", { class: "btn", title: "Discard", onclick: () => clearOutput() }, icon("Trash2", 14)));
  outputActions.classList.remove("hidden");
}

function insertFormula(f: string) {
  const { row, col } = S.sel.active;
  if (ops.commitInput(row, col, f)) {
    toast(`Formula added to ${addr(row, col)}`);
    clearOutput();
  }
}

function insertTable(rows: string[][], at: Range | null, replace: boolean) {
  const sh = S.wb.sheet;
  const start = at ? { row: at.r1, col: at.c1 } : S.sel.active;
  const width = Math.max(...rows.map((r) => r.length));
  ops.tx(replace ? "AI: Clean Data" : "AI: Insert Table", () => {
    if (replace && at) {
      for (let r = at.r1; r <= at.r2; r++) for (let c = at.c1; c <= at.c2; c++) S.wb.setContent(sh, r, c, null);
    }
    rows.forEach((cells, i) => cells.forEach((text, j) => {
      const row = start.row + i, col = start.col + j;
      if (text.startsWith("=")) S.wb.setContent(sh, row, col, null, text.slice(1));
      else {
        const p = parseInput(text, S.settings.currencySymbol);
        S.wb.setContent(sh, row, col, p.value, undefined, p.format);
      }
    }));
    if (!replace) {
      S.wb.styleRange(sh, { r1: start.row, c1: start.col, r2: start.row, c2: start.col + width - 1 }, (s) => ({ ...s, bold: true }));
    }
  });
  ops.autofitCols(Array.from({ length: width }, (_, i) => start.col + i));
  selectRange({ r1: start.row, c1: start.col, r2: start.row + rows.length - 1, c2: start.col + width - 1 }, start);
  toast(`${rows.length} rows ${replace ? "updated" : "added"}`);
  clearOutput();
}

function parseChartSpec(text: string): { type: ChartType; title: string; range?: string } | null {
  const m = /\{[\s\S]*?\}/.exec(text);
  if (!m) return null;
  try {
    const j = JSON.parse(m[0]);
    const types: ChartType[] = ["column", "bar", "line", "area", "pie", "doughnut", "scatter"];
    const type = types.includes(j.type) ? j.type : "column";
    return { type, title: String(j.title ?? "Chart"), range: typeof j.range === "string" && /^[A-Z]+\d+:[A-Z]+\d+$/i.test(j.range) ? j.range.toUpperCase() : undefined };
  } catch {
    return null;
  }
}

// ---------- actions ----------

function needData(): { range: Range; text: string } | null {
  const c = dataContext();
  if (!c) toast("Select some data first.");
  return c;
}

function runPrompt() {
  const q = input.value.trim();
  if (!q) return;
  const c = dataContext();
  const wantsTable = mode === "table" || /^(create|make|generate|build|list)\b.*\b(table|list|schedule|plan|budget|tracker)/i.test(q);
  const wantsFormula = /\bformula\b|\bcalculate\b|\bwork out\b/i.test(q) && !wantsTable;
  const where = `The active cell is ${addr(S.sel.active.row, S.sel.active.col)}.`;
  const data = c ? `\n\nData:\n<data>\n${c.text}\n</data>` : "\n\nThe sheet is empty.";
  if (wantsTable) {
    start(`${q}\n\nReply with the table only, as a Markdown table with a header row. Use plain values (numbers without currency symbols or thousands separators, dates as dd/mm/yyyy), or Excel formulas starting with = where a total or calculation belongs (the table's top-left cell will be ${addr(S.sel.active.row, S.sel.active.col)}).`, "table", null);
  } else if (wantsFormula) {
    start(`${q}\n\n${where}${data}\n\nReply with the formula in a code block on its own line, then one or two sentences explaining it.`, "formula", null);
  } else {
    start(`${q}\n\n${where}${data}\n\nAnswer concisely in Markdown. If a formula answers the question, include it in a code block. If a table helps, use a Markdown table.`, "answer", null);
  }
  mode = mode === "table" ? "answer" : mode;
}

export function formulaHelper() {
  toggleAiPane(true);
  input.value = "Write a formula to ";
  input.focus();
  input.setSelectionRange(input.value.length, input.value.length);
}

export function explainFormula() {
  const { row, col } = S.sel.active;
  const cell = S.wb.getCell(S.wb.sheet, row, col);
  if (!cell?.f) return toast("Select a cell that contains a formula.");
  const c = dataContext();
  const v = S.wb.value(S.wb.sheet, row, col);
  start(`Explain this Excel formula in cell ${addr(row, col)} in plain English, step by step, for someone who isn't a spreadsheet expert. If it shows an error or could be simpler or more robust, say how to fix or improve it (with the corrected formula in a code block).\n\nFormula: =${cell.f}\nCurrent result: ${isErr(v) ? v.code : String(v)}${c ? `\n\nNearby data:\n<data>\n${c.text}\n</data>` : ""}`, "formula", null);
}

export function analyseData() {
  const c = needData();
  if (!c) return;
  start(`Analyse this data. Describe what it contains, then give totals, averages, highs and lows, trends and anything unusual, as short Markdown sections with bullet points. Suggest one or two useful formulas or charts.\n\n<data>\n${c.text}\n</data>`, "answer", c.range);
}

function insights() {
  const c = needData();
  if (!c) return;
  start(`Give the five most useful insights from this data as short bullet points with the numbers that support them.\n\n<data>\n${c.text}\n</data>`, "answer", c.range);
}

export function generateTable(request: string) {
  start(`${request}\n\nReply with the table only, as a Markdown table with a header row. Use plain values (numbers without currency symbols or thousands separators, dates as dd/mm/yyyy), or Excel formulas starting with = where a total or calculation belongs (the table's top-left cell will be ${addr(S.sel.active.row, S.sel.active.col)}).`, "table", null);
}

export function cleanData() {
  const c = needData();
  if (!c) return;
  if (c.range.r2 - c.range.r1 >= MAX_ROWS_SENT) return toast(`Select up to ${MAX_ROWS_SENT} rows to clean at a time.`);
  start(`Clean up this data: trim extra spaces, use consistent capitalisation for names and places, standardise dates to dd/mm/yyyy, phone numbers and postcodes to UK formats, remove obvious duplicate rows, and fix clear typos. Keep the same columns in the same order and keep the header row.\n\nReply with the cleaned data only, as a Markdown table (without the row-number column), then a short bullet list of what you changed.\n\n<data>\n${c.text}\n</data>`, "replace", c.range);
}

export function suggestChart() {
  const c = needData();
  if (!c) return;
  start(`Suggest the best chart for this data. Reply with JSON on the first line, like {"type":"column","title":"Sales by month","range":"A1:C13"} where type is one of column, bar, line, area, pie, doughnut, scatter and range is the cells to chart (including headers), then one sentence explaining why.\n\n<data>\n${c.text}\n</data>`, "chart", c.range);
}
