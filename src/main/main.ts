import { app, BrowserWindow, dialog, ipcMain, Menu, shell, session, type MenuItemConstructorOptions } from "electron";
import { createHash } from "node:crypto";
import { promises as fs } from "node:fs";
import path from "node:path";
import { FORMATS, OPEN_EXTENSIONS, formatFromName, formatInfo, saveExt, saveFormatFromName } from "../shared/formats";
import type { AiRequest, BookFormat, OpenedFile, PdfRequest, PrintRequest, PrintResult, SaveRequest, MenuCommand, SaveFormat } from "../shared/types";
import { addRecent, getRecent, getSettings, setApiKey, updateSettings } from "./settings";
import { listModels, pullOllamaModel, streamAi } from "./ai";
import { initUpdater, checkForUpdates, installUpdate } from "./updater";

const isE2E = !!process.env.ASD_E2E_DIR;
let win: BrowserWindow | null = null;
let dirty = false;
let forceClose = false;
const aiJobs = new Map<string, AbortController>();



function send(cmd: MenuCommand) {
  win?.webContents.send("menu", cmd);
}

// ---------- window ----------

function createWindow() {
  win = new BrowserWindow({
    width: 1400,
    height: 900,
    minWidth: 900,
    minHeight: 600,
    title: "A.S.D Excel",
    backgroundColor: "#f3f3f3",
    show: false,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      spellcheck: false,
      plugins: true, // built-in PDF viewer for the print preview
    },
  });

  win.loadFile(path.join(__dirname, "../renderer/index.html"));
  win.once("ready-to-show", () => {
    win?.maximize();
    win?.show();
  });

  // Links open in the user's browser, never inside the app.
  win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//i.test(url)) shell.openExternal(url);
    return { action: "deny" };
  });
  win.webContents.on("will-navigate", (e, url) => {
    if (!url.startsWith("file://")) {
      e.preventDefault();
      if (/^https?:\/\//i.test(url)) shell.openExternal(url);
    }
  });

  // Right-click menu for text boxes (the grid shows its own menu).
  win.webContents.on("context-menu", (_e, params) => {
    const items: MenuItemConstructorOptions[] = [];
    if (params.isEditable) {
      items.push({ role: "cut" }, { role: "copy" }, { role: "paste" }, { type: "separator" }, { role: "selectAll" });
    } else if (params.selectionText) {
      items.push({ role: "copy" });
    }
    if (!app.isPackaged) items.push({ type: "separator" }, { label: "Inspect", click: () => win?.webContents.inspectElement(params.x, params.y) });
    if (items.length) Menu.buildFromTemplate(items).popup();
  });

  win.on("close", async (e) => {
    if (forceClose || !dirty || isE2E) return;
    e.preventDefault();
    const choice = await askDiscard();
    if (choice === "discard") {
      forceClose = true;
      win?.close();
    } else if (choice === "save") {
      send("saveAndClose");
    }
  });
  win.on("closed", () => (win = null));
}

async function askDiscard(): Promise<"save" | "discard" | "cancel"> {
  if (!win) return "discard";
  const { response } = await dialog.showMessageBox(win, {
    type: "warning",
    buttons: ["Save", "Don't Save", "Cancel"],
    defaultId: 0,
    cancelId: 2,
    title: "Unsaved changes",
    message: "Do you want to save your changes to this workbook?",
    detail: "Your changes will be lost if you don't save them.",
  });
  return (["save", "discard", "cancel"] as const)[response];
}

// ---------- file helpers ----------

function e2ePath(name: string) {
  return path.join(process.env.ASD_E2E_DIR!, name);
}

async function readDoc(filePath: string): Promise<OpenedFile> {
  const buf = await fs.readFile(filePath);
  const format: BookFormat | null = formatFromName(filePath, buf.subarray(0, 12).toString("base64"));
  if (!format) throw new Error(`Unsupported file type: ${path.extname(filePath) || "(none)"}`);
  const text = formatInfo(format).text;
  return {
    path: filePath,
    name: path.basename(filePath),
    format,
    data: text ? decodeText(buf) : buf.toString("base64"),
    encoding: text ? "utf8" : "base64",
  };
}

/** CSV files from Excel are often UTF-8 with a BOM, or Windows-1252. */
function decodeText(buf: Buffer): string {
  if (buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) return buf.subarray(3).toString("utf8");
  if (buf[0] === 0xff && buf[1] === 0xfe) return buf.subarray(2).toString("utf16le");
  const utf8 = buf.toString("utf8");
  if (!utf8.includes("\uFFFD")) return utf8;
  return new TextDecoder("windows-1252").decode(buf);
}

const filterFor = (f: SaveFormat | "pdf"): Electron.FileFilter =>
  f === "pdf" ? { name: "PDF", extensions: ["pdf"] } : { name: formatInfo(f).label, extensions: formatInfo(f).ext.slice(0, 1) };

function withExt(name: string, ext: string) {
  return name.replace(/\.[^.\\/]+$/, "") + "." + ext;
}

function mmToIn(mm: number) {
  return mm / 25.4;
}

// ---------- IPC ----------

function registerIpc() {
  ipcMain.handle("file:open", async (_e, filePath?: string) => {
    let target = filePath;
    if (!target) {
      const res = await dialog.showOpenDialog(win!, {
        title: "Open",
        properties: ["openFile"],
        filters: [
          { name: "All Spreadsheets", extensions: OPEN_EXTENSIONS },
          ...FORMATS.filter((f) => f.canOpen).map((f) => ({ name: f.label, extensions: f.ext })),
          { name: "All Files", extensions: ["*"] },
        ],
      });
      if (res.canceled || !res.filePaths[0]) return null;
      target = res.filePaths[0];
    }
    return readDoc(target);
  });

  // Save As: the chosen format's filter comes first; the extension typed or picked decides the format.
  ipcMain.handle("file:pickSavePath", async (_e, req: { suggestedName: string; format: SaveFormat; formats: SaveFormat[] }) => {
    const suggested = withExt(req.suggestedName || "Book1", saveExt(req.format));
    if (isE2E) return { path: e2ePath(suggested), format: req.format };
    const order = [req.format, ...req.formats.filter((f) => f !== req.format)];
    const res = await dialog.showSaveDialog(win!, { title: "Save As", defaultPath: suggested, filters: order.map(filterFor) });
    if (res.canceled || !res.filePath) return null;
    const format = saveFormatFromName(res.filePath);
    if (format && req.formats.includes(format)) return { path: res.filePath, format };
    return { path: withExt(res.filePath, saveExt(req.format)), format: req.format };
  });

  ipcMain.handle("file:save", async (_e, req: SaveRequest) => {
    let target = req.path ?? null;
    if (!target) {
      const suggested = withExt(req.suggestedName || "Book1", saveExt(req.format));
      if (isE2E) target = e2ePath(suggested);
      else {
        const res = await dialog.showSaveDialog(win!, {
          title: "Save As",
          defaultPath: suggested,
          filters: [filterFor(req.format)],
        });
        if (res.canceled || !res.filePath) return null;
        target = res.filePath;
      }
    }
    // CSV gets a byte order mark so Excel reads accented letters and £ correctly.
    const bom = req.format === "csv" || req.format === "tsv" ? "\uFEFF" : "";
    const buf = req.encoding === "base64" ? Buffer.from(req.data, "base64") : Buffer.from(bom + req.data, "utf8");
    await fs.writeFile(target, buf);
    return { path: target, name: path.basename(target), format: req.format };
  });

  ipcMain.handle("file:exportPdf", async (_e, req: PdfRequest) => {
    const suggested = withExt(req.suggestedName || "Book1", "pdf");
    let target: string;
    if (isE2E) target = e2ePath(suggested);
    else {
      const res = await dialog.showSaveDialog(win!, { title: "Export PDF", defaultPath: suggested, filters: [filterFor("pdf")] });
      if (res.canceled || !res.filePath) return null;
      target = res.filePath;
    }
    await fs.writeFile(target, await renderPdf(req));
    if (!isE2E) shell.openPath(target);
    return target;
  });

  // Print preview: the same PDF the printer gets, shown in the File ▸ Print page.
  ipcMain.handle("print:preview", async (_e, req: PdfRequest) => {
    const pdf = await renderPdf(req);
    return pdf.toString("base64");
  });

  ipcMain.handle("print:printers", async () => {
    try {
      const list = await win!.webContents.getPrintersAsync();
      return list.map((p) => ({ name: p.name, displayName: p.displayName || p.name, isDefault: !!(p as { isDefault?: boolean }).isDefault }));
    } catch {
      return [];
    }
  });

  ipcMain.handle("file:print", async (_e, req: PrintRequest) => {
    // Named page sizes are the most reliable across Windows printer drivers; custom
    // micron sizes make some drivers fail without showing anything.
    win!.setBackgroundColor("#ffffff");
    return new Promise<PrintResult>((resolve) => {
      win!.webContents.print(
        {
          silent: !!req.deviceName && !req.showDialog,
          deviceName: req.deviceName || undefined,
          copies: Math.max(1, Math.min(99, req.copies || 1)),
          printBackground: true,
          landscape: req.page.orientation === "landscape",
          pageSize: req.page.size,
          margins: { marginType: "none" },
          ...(req.pageRanges?.length ? { pageRanges: req.pageRanges } : {}),
        },
        (success, failureReason) => {
          win?.setBackgroundColor("#f3f3f3");
          resolve(success ? { ok: true } : { ok: false, reason: failureReason || "unknown" });
        },
      );
    });
  });

  // Fallback: open the document as a PDF in the default PDF app (Edge, Acrobat…), which can always print.
  ipcMain.handle("print:viaPdf", async (_e, req: PdfRequest) => {
    const name = withExt((req.suggestedName || "Book1").replace(/[\\/:*?"<>|]/g, "_"), "pdf");
    const target = path.join(app.getPath("temp"), `ASD-Excel-print-${Date.now()}-${name}`);
    await fs.writeFile(target, await renderPdf(req));
    if (!isE2E) {
      const err = await shell.openPath(target);
      if (err) throw new Error(err);
    }
    return target;
  });

  ipcMain.handle("file:pickImage", async () => {
    const res = await dialog.showOpenDialog(win!, {
      title: "Insert Picture",
      properties: ["openFile"],
      filters: [{ name: "Images", extensions: ["png", "jpg", "jpeg", "gif", "bmp", "webp"] }],
    });
    if (res.canceled || !res.filePaths[0]) return null;
    const p = res.filePaths[0];
    const ext = path.extname(p).slice(1).toLowerCase();
    const mime = ext === "jpg" ? "jpeg" : ext;
    const data = await fs.readFile(p);
    return { name: path.basename(p), dataUrl: `data:image/${mime};base64,${data.toString("base64")}` };
  });

  ipcMain.handle("settings:get", () => getSettings());
  ipcMain.handle("settings:set", async (_e, patch) => {
    const s = await updateSettings(patch);
    return s;
  });
  ipcMain.handle("settings:setApiKey", async (_e, provider: string, key: string | null) => {
    await setApiKey(provider, key);
    return getSettings();
  });
  ipcMain.handle("ai:listModels", (_e, provider: string, opts: { url?: string; freeOnly?: boolean }) => listModels(provider, opts));
  ipcMain.handle("ai:ollamaPull", (e, model: string, url?: string) =>
    pullOllamaModel(model, url, (p) => {
      if (!e.sender.isDestroyed()) e.sender.send("ai:ollamaPull", p);
    }),
  );
  ipcMain.handle("app:version", () => app.getVersion());
  ipcMain.handle("update:check", (_e, manual: boolean) => checkForUpdates(manual));
  ipcMain.on("update:install", () => installUpdate());

  ipcMain.on("ai:start", (e, req: AiRequest) => {
    const ctrl = new AbortController();
    aiJobs.set(req.id, ctrl);
    const reply = (msg: unknown) => {
      if (!e.sender.isDestroyed()) e.sender.send("ai:event", msg);
    };
    streamAi(req, ctrl.signal, (text) => reply({ id: req.id, type: "text", text }))
      .then(() => reply({ id: req.id, type: "done" }))
      .catch((err: unknown) => {
        if (ctrl.signal.aborted) reply({ id: req.id, type: "done" });
        else reply({ id: req.id, type: "error", message: friendlyError(err) });
      })
      .finally(() => aiJobs.delete(req.id));
  });
  ipcMain.on("ai:cancel", (_e, id: string) => aiJobs.get(id)?.abort());

  ipcMain.on("doc:dirty", (_e, isDirty: boolean, title: string) => {
    dirty = isDirty;
    win?.setTitle(`${isDirty ? "• " : ""}${title} – A.S.D Excel`);
  });
  ipcMain.handle("doc:confirmDiscard", () => askDiscard());
  ipcMain.handle("doc:addRecent", (_e, p: string) => addRecent(p));
  ipcMain.handle("doc:getRecent", () => getRecent());
  ipcMain.on("win:fullscreen", () => win?.setFullScreen(!win.isFullScreen()));

  const recoveryFile = () => path.join(app.getPath("userData"), "recovery.json");
  ipcMain.handle("recovery:write", async (_e, json: string | null) => {
    if (json === null) await fs.rm(recoveryFile(), { force: true });
    else await fs.writeFile(recoveryFile(), json, "utf8");
  });
  ipcMain.handle("recovery:read", async () => {
    try {
      return await fs.readFile(recoveryFile(), "utf8");
    } catch {
      return null;
    }
  });

  const versionDir = (key: string) =>
    path.join(app.getPath("userData"), "versions", createHash("sha1").update(key).digest("hex").slice(0, 16));
  ipcMain.handle("versions:add", async (_e, key: string, json: string) => {
    const dir = versionDir(key);
    await fs.mkdir(dir, { recursive: true });
    await fs.writeFile(path.join(dir, `${Date.now()}.json`), json, "utf8");
    const files = (await fs.readdir(dir)).filter((f) => f.endsWith(".json")).sort();
    for (const old of files.slice(0, Math.max(0, files.length - 50))) await fs.rm(path.join(dir, old), { force: true });
  });
  ipcMain.handle("versions:list", async (_e, key: string) => {
    try {
      const dir = versionDir(key);
      const files = (await fs.readdir(dir)).filter((f) => /^\d+\.json$/.test(f)).sort().reverse();
      return Promise.all(
        files.map(async (f) => ({ id: f, date: new Date(parseInt(f, 10)).toISOString(), size: (await fs.stat(path.join(dir, f))).size })),
      );
    } catch {
      return [];
    }
  });
  ipcMain.handle("versions:get", async (_e, key: string, id: string) => {
    if (!/^\d+\.json$/.test(id)) return null;
    try {
      return await fs.readFile(path.join(versionDir(key), id), "utf8");
    } catch {
      return null;
    }
  });
  ipcMain.on("win:close", () => {
    forceClose = true;
    win?.close();
  });
  ipcMain.on("shell:openExternal", (_e, url: string) => {
    if (/^https?:\/\//i.test(url)) shell.openExternal(url);
  });
}

async function renderPdf(req: PdfRequest): Promise<Buffer> {
  const m = req.page.margins;
  // The page margins are painted with the window background, so make it white while rendering.
  win!.setBackgroundColor("#ffffff");
  try {
    return await win!.webContents.printToPDF({
      pageSize: req.page.size,
      landscape: req.page.orientation === "landscape",
      printBackground: true,
      margins: { top: mmToIn(m.top), bottom: mmToIn(m.bottom), left: mmToIn(m.left), right: mmToIn(m.right) },
      displayHeaderFooter: req.pageNumbers,
      headerTemplate: "<span></span>",
      footerTemplate:
        '<div style="width:100%;font-size:9px;color:#666;text-align:center;font-family:Segoe UI,Arial,sans-serif">' +
        'Page <span class="pageNumber"></span> of <span class="totalPages"></span></div>',
    });
  } finally {
    win!.setBackgroundColor("#f3f3f3");
  }
}

function friendlyError(err: unknown): string {
  const status = (err as { status?: number })?.status;
  if (err instanceof Error && err.name === "AiError") return err.message;
  if (status === 401) return "The API key was rejected. Check it in AI ▸ AI Settings.";
  if (status === 429) return "Too many requests right now. Wait a moment and try again.";
  if (status && status >= 500) return "The AI service is having trouble. Try again shortly.";
  const msg = err instanceof Error ? err.message : String(err);
  if (/fetch failed|ECONNREFUSED/i.test(msg)) return "Couldn't reach the AI service. Check your internet connection, or that your local AI app is running.";
  return msg;
}

// ---------- startup ----------

function fileArg(argv: string[]): string | null {
  const candidate = argv.slice(app.isPackaged ? 1 : 2).find((a) => !a.startsWith("-") && !!formatFromName(a));
  return candidate ? path.resolve(candidate) : null;
}

if (!app.requestSingleInstanceLock() && !isE2E) {
  app.quit();
} else {
  app.on("second-instance", (_e, argv) => {
    const f = fileArg(argv);
    if (win) {
      if (win.isMinimized()) win.restore();
      win.focus();
      if (f) win.webContents.send("open-path", f);
    }
  });

  app.whenReady().then(async () => {
    // Allow the page to list installed fonts (Local Font Access API).
    session.defaultSession.setPermissionRequestHandler((_wc, permission, cb) => {
      // Clipboard reading lets the ribbon's Paste button work (Ctrl+V uses the paste event instead).
      cb((permission as string) === "local-fonts" || permission === "clipboard-sanitized-write" || permission === "clipboard-read");
    });
    session.defaultSession.setPermissionCheckHandler((_wc, permission) => ["local-fonts", "clipboard-read", "clipboard-sanitized-write"].includes(permission as string));
    registerIpc();
    // The ribbon replaces the menu bar; shortcuts are handled in the page.
    Menu.setApplicationMenu(null);
    createWindow();
    initUpdater(() => win);
    const f = fileArg(process.argv);
    if (f) win!.webContents.once("did-finish-load", () => win?.webContents.send("open-path", f));
  });

  app.on("window-all-closed", () => {
    for (const c of aiJobs.values()) c.abort();
    app.quit();
  });
}
