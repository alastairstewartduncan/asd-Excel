// The File tab ("backstage") view: Home/New, Open, Save, Export, Print, History, Options.
import { S } from "../state";
import { h, icon } from "./dom";
import { run } from "../commands";
import * as book from "../bookops";
import { templateGallery } from "../dialogs";
import { focusGrid } from "../grid/grid";
import logoMark from "../assets/logo-mark.png";
import { MOBILE } from "../platform";

let root: HTMLElement;
let content: HTMLElement;

export function buildBackstage(): HTMLElement {
  content = h("div", { class: "bs-content" });
  const nav = h("nav", { class: "bs-nav" },
    h("button", { class: "bs-back", title: "Back to workbook", onclick: () => closeBackstage() }, icon("ArrowLeft", 20)),
    h("div", { class: "bs-brand" }, h("img", { src: logoMark, alt: "" }), h("div", {}, h("div", { class: "bs-brand-1" }, "A.S.D"), h("div", { class: "bs-brand-2" }, "Excel"))),
    ...([["home", "Home", "House"], ["new", "New", "FilePlus"], ["open", "Open", "FolderOpen"]] as const).map(([id, label, ico]) => navBtn(id, label, ico)),
    h("div", { class: "bs-sep" }),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.save"); } }, icon("Save", 18), "Save"),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.saveAs"); } }, icon("Save", 18), "Save As"),
    MOBILE ? h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.share"); } }, icon("Share2", 18), "Share") : null,
    navBtn("export", "Export", "FileOutput"),
    navBtn("print", "Print", "Printer"),
    navBtn("history", "Version History", "History"),
    h("span", { class: "flex" }),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.options"); } }, icon("Settings", 18), "Options"),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("help.about"); } }, icon("Info", 18), "About"));
  root = h("div", { class: "backstage", id: "backstage" }, nav, content);
  root.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeBackstage();
  });
  return root;
}

function navBtn(id: string, label: string, ico: string) {
  return h("button", { class: "bs-item", "data-bs": id, onclick: () => show(id) }, icon(ico, 18), label);
}

export function openBackstage(section = "home") {
  document.body.classList.add("show-backstage");
  show(section);
  setTimeout(() => (root.querySelector(".bs-back") as HTMLElement)?.focus(), 0);
}

export function closeBackstage() {
  document.body.classList.remove("show-backstage");
  focusGrid();
}

async function show(id: string) {
  root.querySelectorAll<HTMLElement>("[data-bs]").forEach((b) => b.classList.toggle("active", b.dataset.bs === id));
  content.innerHTML = "";
  switch (id) {
    case "home":
    case "new": {
      content.append(h("h1", {}, id === "home" ? greeting() : "New"), templateGallery((t) => {
        closeBackstage();
        book.newWorkbook(t.id === "blank" ? undefined : t);
      }));
      if (id === "home") content.append(h("h2", {}, "Recent"), await recentList());
      break;
    }
    case "open":
      content.append(
        h("h1", {}, "Open"),
        h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run("file.open"); } }, icon("FolderOpen", 28),
          h("div", {}, h("strong", {}, "Browse"), h("div", { class: "muted small" }, "Excel workbooks (.xlsx, .xlsm), CSV and tab-separated text files"))),
        h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run("file.importCsv"); } }, icon("FileInput", 28),
          h("div", {}, h("strong", {}, "Import CSV into a new sheet"), h("div", { class: "muted small" }, "Adds the file's data to this workbook as another sheet"))),
        h("h2", {}, "Recent"),
        await recentList());
      break;
    case "export":
      content.append(
        h("h1", {}, "Export"),
        ...(MOBILE ? [h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run("file.share"); } }, icon("Share2", 28),
          h("div", {}, h("strong", {}, "Share a copy"), h("div", { class: "muted small" }, "Send the workbook by email, WhatsApp, Drive or any other app.")))] : []),
        ...([
          ["file.pdf", "PDF", "Fixed layout for sharing and printing, using the sheet's page setup.", "FileDown"],
          ["file.export.xlsx", "Excel workbook (.xlsx)", "Opens in Microsoft Excel, Google Sheets, Numbers and LibreOffice.", "FileSpreadsheet"],
          ["file.export.csv", "CSV (comma separated)", "The current sheet's values, for importing into other programs.", "FileText"],
          ["file.export.tsv", "Text (tab separated)", "The current sheet's values separated by tabs.", "FileText"],
          ["file.export.html", "Web page (.html)", "The current sheet as a formatted table, for publishing or emailing.", "Globe"],
        ] as const).map(([cmd, title, desc, ico]) =>
          h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run(cmd); } }, icon(ico, 28), h("div", {}, h("strong", {}, title), h("div", { class: "muted small" }, desc)))));
      break;
    case "print":
      content.append(printView());
      break;
    case "history":
      closeBackstage();
      book.showVersionHistory();
      break;
  }
}

function greeting() {
  const hr = new Date().getHours();
  const name = S.settings.authorName ? `, ${S.settings.authorName.split(" ")[0]}` : "";
  return `${hr < 12 ? "Good morning" : hr < 18 ? "Good afternoon" : "Good evening"}${name}`;
}

async function recentList(): Promise<HTMLElement> {
  const recent = await window.api.getRecent();
  const list = h("div", { class: "recent-list" });
  if (!recent.length) list.append(h("p", { class: "muted" }, "Workbooks you open or save will appear here."));
  for (const p of recent) {
    const name = p.split(/[\\/]/).pop() ?? p;
    list.append(h("button", { class: "recent-item", onclick: () => { closeBackstage(); book.openWorkbook(p); } },
      icon(/\.xls[xm]$/i.test(p) ? "FileSpreadsheet" : "FileText", 20), h("div", {}, h("div", {}, name), h("div", { class: "muted small" }, where(p)))));
  }
  return list;
}

/** A readable location for a recent file (the Android app keeps its own short form). */
function where(p: string) {
  if (p.startsWith("docs:")) return `Documents/${p.slice(5)}`;
  if (p.startsWith("data:")) return "Saved in A.S.D Excel";
  return p;
}

/** Android: the phone's own print screen does printers and Save as PDF. */
function mobilePrintView(): HTMLElement {
  const p = S.wb.sheet.print;
  const what = h("select", { class: "input" }, h("option", { value: "sheet" }, "Active sheet"), h("option", { value: "all" }, "Entire workbook")) as HTMLSelectElement;
  const go = () => {
    closeBackstage();
    book.printWorkbook({ all: what.value === "all" });
  };
  return h("div", { class: "print-side mobile-print" },
    h("h1", {}, "Print"),
    h("p", { class: "muted" }, "Choose a printer, or Save as PDF, on the next screen."),
    h("label", { class: "field" }, h("span", {}, "What to print"), what),
    h("div", { class: "print-setting" }, icon("File", 16), h("span", {}, `${p.size}, ${p.orientation === "landscape" ? "Landscape" : "Portrait"}`)),
    h("div", { class: "print-setting" }, icon("Shrink", 16), h("span", {}, p.fitWidth ? "Fit all columns on one page" : "Actual size")),
    h("div", { class: "print-setting" }, icon("Crop", 16), h("span", {}, p.area ? `Print area ${p.area}` : "Used area of the sheet")),
    h("div", { class: "print-actions" },
      h("button", { class: "btn primary", onclick: go }, icon("Printer", 15), " Print or save as PDF"),
      h("button", { class: "btn", onclick: () => { closeBackstage(); run("layout.setup"); } }, icon("Settings2", 15), " Page Setup")));
}

// ---------- Print (settings on the left, live preview on the right) ----------

let lastPrinter = "";
let previewUrl = "";

function printView(): HTMLElement {
  if (MOBILE) return mobilePrintView();
  const p = S.wb.sheet.print;
  const printer = h("select", { class: "input" }, h("option", { value: "" }, "Loading printers…")) as HTMLSelectElement;
  const copies = h("input", { class: "input", type: "number", min: "1", max: "99", value: "1", style: "width:70px" }) as HTMLInputElement;
  const pages = h("input", { class: "input", placeholder: "All pages (or e.g. 1-3, 5)" }) as HTMLInputElement;
  const what = h("select", { class: "input" }, h("option", { value: "sheet" }, "Print active sheet"), h("option", { value: "all" }, "Print entire workbook")) as HTMLSelectElement;
  const preview = h("div", { class: "print-preview" }, h("div", { class: "muted" }, "Preparing preview…"));
  const all = () => what.value === "all";
  const doPrint = async (showDialog: boolean) => {
    lastPrinter = printer.value;
    closeBackstage();
    await book.printWorkbook({ deviceName: printer.value || undefined, copies: +copies.value || 1, pages: pages.value, showDialog, all: all() });
  };
  window.api.listPrinters().then((list) => {
    printer.innerHTML = "";
    if (!list.length) printer.append(h("option", { value: "" }, "Choose in the Windows print window"));
    const pick = lastPrinter || list.find((x) => x.isDefault)?.name || list[0]?.name || "";
    for (const x of list) printer.append(h("option", { value: x.name, selected: x.name === pick }, x.displayName + (x.isDefault ? " (default)" : "")));
  });
  const renderPreview = async () => {
    preview.innerHTML = "";
    preview.append(h("div", { class: "muted" }, "Preparing preview…"));
    try {
      if (previewUrl) URL.revokeObjectURL(previewUrl);
      previewUrl = await book.printPreviewUrl(all());
      preview.innerHTML = "";
      preview.append(h("embed", { src: `${previewUrl}#toolbar=0&navpanes=0&view=Fit`, type: "application/pdf", class: "print-embed" }));
    } catch {
      preview.innerHTML = "";
      preview.append(h("div", { class: "muted" }, "Preview isn't available, but you can still print."));
    }
  };
  what.addEventListener("change", renderPreview);
  setTimeout(renderPreview, 50);

  return h("div", { class: "print-layout" },
    h("div", { class: "print-side" },
      h("h1", {}, "Print"),
      h("div", { class: "row gap", style: "align-items:flex-end" },
        h("button", { class: "print-big", onclick: () => doPrint(false) }, icon("Printer", 30), h("span", {}, "Print")),
        h("label", { class: "field" }, h("span", {}, "Copies"), copies)),
      h("label", { class: "field" }, h("span", {}, "Printer"), printer),
      h("label", { class: "field" }, h("span", {}, "What to print"), what),
      h("label", { class: "field" }, h("span", {}, "Pages"), pages),
      h("div", { class: "print-setting" }, icon("File", 16), h("span", {}, `${p.size}, ${p.orientation === "landscape" ? "Landscape" : "Portrait"}`)),
      h("div", { class: "print-setting" }, icon("Shrink", 16), h("span", {}, p.fitWidth ? "Fit all columns on one page" : "Actual size")),
      h("div", { class: "print-setting" }, icon("Crop", 16), h("span", {}, p.area ? `Print area ${p.area}` : "Used area of the sheet")),
      h("div", { class: "print-actions" },
        h("button", { class: "btn", onclick: () => { closeBackstage(); run("layout.setup"); } }, icon("Settings2", 15), " Page Setup"),
        h("button", { class: "btn", onclick: () => doPrint(true) }, icon("SlidersHorizontal", 15), " Printer properties…"),
        h("button", { class: "btn", onclick: () => { closeBackstage(); book.printViaPdf(all()); } }, icon("FileDown", 15), " Print from PDF viewer"))),
    preview);
}
