// The Android version of window.api: the same interface the Windows app's preload bridge
// gives the page, built on Capacitor plugins instead of Electron.
import { App } from "@capacitor/app";
import { Directory, Encoding, Filesystem } from "@capacitor/filesystem";
import { Share } from "@capacitor/share";
import { StatusBar } from "@capacitor/status-bar";
import type { AiEvent, Api, OpenedFile, SaveFormat, SaveResult, UpdateStatus, VersionInfo } from "../shared/types";
import { FORMATS, formatFromName, formatInfo, saveExt } from "../shared/formats";
import { streamAi, listModels, pullOllamaModel, AiError } from "../main/ai";
import * as settings from "./settings";
import { AsdNative } from "./native";
import { confirmBox, h, openDialog, prompt, toast } from "../renderer/ui/dom";

const REPO = "alastairstewartduncan/asd-excel";
/** Folder for workbooks in the phone's shared Documents folder (visible in the Files app). */
const DOCS_FOLDER = "A.S.D Excel";

// ---------- small helpers ----------

type Listener<T> = (v: T) => void;
/** Events for the page. Ones sent before anything listens wait for the first listener. */
function emitter<T>() {
  const set = new Set<Listener<T>>();
  const pending: T[] = [];
  return {
    on(cb: Listener<T>) {
      set.add(cb);
      pending.splice(0).forEach((v) => cb(v));
      return () => void set.delete(cb);
    },
    emit(v: T) {
      if (set.size) set.forEach((cb) => cb(v));
      else pending.push(v);
    },
  };
}

const aiEvents = emitter<AiEvent>();
const updateEvents = emitter<UpdateStatus>();
const pullEvents = emitter<Parameters<Parameters<Api["onOllamaPull"]>[0]>[0]>();
const openPathEvents = emitter<string>();

function b64ToText(b64: string): string {
  const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
  return new TextDecoder("utf-8").decode(bytes);
}

function textToB64(text: string): string {
  const bytes = new TextEncoder().encode(text);
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s);
}

/** Where a saved file lives: "docs:<path>" (shared Documents) or "data:<path>" (inside the app). */
function parseLocation(p: string): { directory: Directory; path: string } | null {
  const m = p.match(/^(docs|data):(.+)$/);
  if (!m) return null;
  return { directory: m[1] === "docs" ? Directory.Documents : Directory.Data, path: m[2] };
}

function baseName(p: string) {
  return decodeURIComponent(p.split(/[\\/]/).pop() || p);
}

function readAsDataUrl(f: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result));
    r.onerror = () => reject(r.error);
    r.readAsDataURL(f);
  });
}

/** Shows Android's file picker. Resolves null if the person backs out. */
function pickFile(accept: string): Promise<File | null> {
  return new Promise((resolve) => {
    const input = h("input", { type: "file", accept, style: "display:none" }) as HTMLInputElement;
    let done = false;
    const finish = (f: File | null) => {
      if (done) return;
      done = true;
      input.remove();
      resolve(f);
    };
    input.addEventListener("change", () => finish(input.files?.[0] ?? null));
    input.addEventListener("cancel", () => finish(null));
    document.body.append(input);
    input.click();
  });
}

// Android's file picker filters by MIME type; extensions help where it knows them. Some file apps label
// spreadsheets as plain bytes, so those are allowed too and the format is worked out from the name.
const BOOK_TYPES = [...new Set([...FORMATS.filter((f) => f.canOpen).flatMap((f) => [...f.mime, ...f.ext.map((e) => `.${e}`)]), "application/octet-stream"])].join(",");

function opened(name: string, path: string, b64: string): OpenedFile {
  const format = formatFromName(name, b64) ?? "csv";
  return formatInfo(format).text
    ? { path, name, format, data: b64ToText(b64).replace(/^\uFEFF/, ""), encoding: "utf8" }
    : { path, name, format, data: b64, encoding: "base64" };
}

async function openFile(path?: string): Promise<OpenedFile | null> {
  if (path && /^(content|file):/i.test(path)) {
    // Shared from another app ("Open with"): read it, then saving asks where to keep a copy.
    const f = await AsdNative.readUri({ uri: path });
    return opened(f.name || baseName(path), "", f.data);
  }
  if (path) {
    const loc = parseLocation(path);
    if (!loc) throw new Error("That file isn't on this phone.");
    const { data } = await Filesystem.readFile(loc);
    const b64 = typeof data === "string" ? data : (await readAsDataUrl(data)).split(",")[1];
    return opened(baseName(loc.path), path, b64);
  }
  const file = await pickFile(BOOK_TYPES);
  if (!file) return null;
  const b64 = (await readAsDataUrl(file)).split(",")[1] ?? "";
  // A picked file can't be written back, so Save asks for a name the first time.
  return opened(file.name, "", b64);
}

async function writeTo(loc: { directory: Directory; path: string }, data: string, encoding: "base64" | "utf8") {
  await Filesystem.writeFile({
    ...loc,
    data: encoding === "utf8" ? textToB64(data) : data,
    recursive: true,
  });
}

async function exists(loc: { directory: Directory; path: string }) {
  try {
    await Filesystem.stat(loc);
    return true;
  } catch {
    return false;
  }
}

function cleanName(name: string) {
  return name.replace(/[\\/:*?"<>|]+/g, "-").replace(/\s+/g, " ").trim().slice(0, 120);
}

/** Saves into Documents/A.S.D Excel, or inside the app if the phone won't allow that. */
async function saveNew(fileName: string, data: string, encoding: "base64" | "utf8"): Promise<string | null> {
  const docs = { directory: Directory.Documents, path: `${DOCS_FOLDER}/${fileName}` };
  const inApp = { directory: Directory.Data, path: `workbooks/${fileName}` };
  for (const [loc, tag] of [[docs, "docs"], [inApp, "data"]] as const) {
    if (await exists(loc)) {
      if (!(await confirmBox("Replace file?", `${fileName} already exists. Replace it?`, "Replace"))) return null;
    }
    try {
      await writeTo(loc, data, encoding);
      return `${tag}:${loc.path}`;
    } catch (err) {
      if (tag === "docs") {
        // Android 9 and older ask for storage permission first.
        try {
          const perm = await Filesystem.requestPermissions();
          if (perm.publicStorage === "granted") {
            await writeTo(loc, data, encoding);
            return `${tag}:${loc.path}`;
          }
        } catch {
          /* fall back to the app's own storage */
        }
        continue;
      }
      throw err;
    }
  }
  return null;
}

/** The Save As screen on a phone: a name and a file type. Returns a "new:<file name>" place for saveFile. */
async function pickSavePath(req: Parameters<Api["pickSavePath"]>[0]): Promise<{ path: string; format: SaveFormat } | null> {
  const input = h("input", { class: "input", value: req.suggestedName.replace(/\.[^.]+$/, ""), style: "width:100%", autocomplete: "off" }) as HTMLInputElement;
  const select = h("select", { class: "input", style: "width:100%" },
    ...req.formats.map((f) => h("option", { value: f, selected: f === req.format }, `${formatInfo(f).label} (.${saveExt(f)})`))) as HTMLSelectElement;
  const body = [h("label", { class: "field" }, h("span", {}, "File name"), input)];
  if (req.formats.length > 1) body.push(h("label", { class: "field" }, h("span", {}, "Save as type"), select));
  const d = openDialog(req.formats.length > 1 ? "Save As" : `Export as ${formatInfo(req.format).label}`, body, [
    { label: "Cancel", value: "cancel" },
    { label: "Save", value: "ok", primary: true },
  ], { width: 420 });
  setTimeout(() => input.select(), 0);
  if ((await d.result) !== "ok") return null;
  const format = (req.formats.length > 1 ? select.value : req.format) as SaveFormat;
  const ext = saveExt(format);
  const base = cleanName(input.value.replace(new RegExp(`\\.${ext}$`, "i"), "")) || "Book1";
  return { path: `new:${base}.${ext}`, format };
}

async function saveFile(req: Parameters<Api["saveFile"]>[0]): Promise<SaveResult | null> {
  let target = req.path ?? null;
  if (!target) {
    const picked = await pickSavePath({ suggestedName: req.suggestedName ?? "Book1", format: req.format, formats: [req.format] });
    if (!picked) return null;
    target = picked.path;
  }
  if (target.startsWith("new:")) {
    const name = target.slice(4);
    const path = await saveNew(name, req.data, req.encoding);
    if (!path) return null;
    if (path.startsWith("docs:")) toast(`Saved to Documents ▸ ${DOCS_FOLDER}`, 3000);
    return { path, name, format: req.format };
  }
  const loc = parseLocation(target);
  if (!loc) throw new Error("Can't save to that place.");
  await writeTo(loc, req.data, req.encoding);
  return { path: target, name: baseName(loc.path), format: req.format };
}

/** Sends a copy of a file to another app (email, Drive, WhatsApp…) with Android's share sheet. */
export async function shareFile(name: string, data: string, encoding: "base64" | "utf8") {
  const path = `share/${cleanName(name)}`;
  await Filesystem.writeFile({ directory: Directory.Cache, path, data: encoding === "utf8" ? textToB64(data) : data, recursive: true });
  const { uri } = await Filesystem.getUri({ directory: Directory.Cache, path });
  await Share.share({ title: name, files: [uri], dialogTitle: `Share ${name}` });
}

// ---------- recovery and version history (inside the app) ----------

function hashKey(key: string) {
  let h1 = 0x811c9dc5;
  for (let i = 0; i < key.length; i++) h1 = Math.imul(h1 ^ key.charCodeAt(i), 16777619);
  return (h1 >>> 0).toString(36);
}

async function addVersion(key: string, json: string) {
  const dir = `versions/${hashKey(key)}`;
  const id = new Date().toISOString().replace(/[:.]/g, "-");
  await Filesystem.writeFile({ directory: Directory.Data, path: `${dir}/${id}.json`, data: json, encoding: Encoding.UTF8, recursive: true });
  // Keep the newest 25.
  const list = await listVersions(key);
  for (const v of list.slice(25)) await Filesystem.deleteFile({ directory: Directory.Data, path: `${dir}/${v.id}.json` }).catch(() => {});
}

async function listVersions(key: string): Promise<VersionInfo[]> {
  try {
    const { files } = await Filesystem.readdir({ directory: Directory.Data, path: `versions/${hashKey(key)}` });
    return files
      .filter((f) => f.name.endsWith(".json"))
      .map((f) => ({ id: f.name.replace(/\.json$/, ""), date: new Date(f.mtime || Date.now()).toISOString(), size: f.size }))
      .sort((a, b) => b.id.localeCompare(a.id));
  } catch {
    return [];
  }
}

async function getVersion(key: string, id: string): Promise<string | null> {
  try {
    const { data } = await Filesystem.readFile({ directory: Directory.Data, path: `versions/${hashKey(key)}/${id}.json`, encoding: Encoding.UTF8 });
    return typeof data === "string" ? data : await data.text();
  } catch {
    return null;
  }
}

async function writeRecovery(json: string | null) {
  const loc = { directory: Directory.Data, path: "recovery.json" };
  if (json === null) await Filesystem.deleteFile(loc).catch(() => {});
  else await Filesystem.writeFile({ ...loc, data: json, encoding: Encoding.UTF8 });
}

async function readRecovery(): Promise<string | null> {
  try {
    const { data } = await Filesystem.readFile({ directory: Directory.Data, path: "recovery.json", encoding: Encoding.UTF8 });
    return typeof data === "string" ? data : await data.text();
  } catch {
    return null;
  }
}

// ---------- updates from GitHub releases ----------

function newer(a: string, b: string) {
  const pa = a.replace(/^v/, "").split(".").map((n) => parseInt(n, 10) || 0);
  const pb = b.replace(/^v/, "").split(".").map((n) => parseInt(n, 10) || 0);
  for (let i = 0; i < 3; i++) if ((pa[i] ?? 0) !== (pb[i] ?? 0)) return (pa[i] ?? 0) > (pb[i] ?? 0);
  return false;
}

async function checkForUpdates(_manual: boolean): Promise<UpdateStatus> {
  const version = __APP_VERSION__;
  try {
    const res = await fetch(`https://api.github.com/repos/${REPO}/releases/latest`, { headers: { Accept: "application/vnd.github+json" } });
    if (!res.ok) throw new Error(`GitHub returned ${res.status}`);
    const rel = (await res.json()) as { tag_name: string; html_url: string; assets?: { name: string; browser_download_url: string }[] };
    const apk = rel.assets?.find((a) => a.name.toLowerCase().endsWith(".apk"));
    const latest = rel.tag_name.replace(/^v/, "");
    const status: UpdateStatus = apk && newer(latest, version)
      ? { state: "portable", version: latest, url: apk.browser_download_url }
      : { state: "none", version, message: `You have the latest version (${version}).` };
    updateEvents.emit(status);
    return status;
  } catch (err) {
    const status: UpdateStatus = { state: "error", message: err instanceof Error ? err.message : String(err) };
    updateEvents.emit(status);
    return status;
  }
}

// ---------- AI ----------

const aiRuns = new Map<string, AbortController>();

function aiStart(req: Parameters<Api["aiStart"]>[0]) {
  const ctl = new AbortController();
  aiRuns.set(req.id, ctl);
  streamAi(req, ctl.signal, (text) => aiEvents.emit({ id: req.id, type: "text", text }))
    .then(() => aiEvents.emit({ id: req.id, type: "done" }))
    .catch((err) => {
      if (ctl.signal.aborted) aiEvents.emit({ id: req.id, type: "done" });
      else aiEvents.emit({ id: req.id, type: "error", message: err instanceof AiError ? err.message : friendlyAiError(err) });
    })
    .finally(() => aiRuns.delete(req.id));
}

function friendlyAiError(err: unknown) {
  const msg = err instanceof Error ? err.message : String(err);
  if (/failed to fetch|network/i.test(msg)) return "Couldn't reach the AI service. Check your internet connection.";
  return msg;
}

// ---------- the bridge ----------

let statusBarHidden = false;

export const mobileApi: Api = {
  platform: "android",
  openFile,
  saveFile,
  pickSavePath,
  // Android's print screen prints the page laid out for print, and has "Save as PDF" as a printer.
  exportPdf: async (req) => {
    await AsdNative.print({ name: req.suggestedName?.replace(/\.[^.]+$/, "") || "A.S.D Excel", size: req.page.size, orientation: req.page.orientation });
    return null;
  },
  print: async (req) => {
    try {
      await AsdNative.print({ name: "A.S.D Excel", size: req.page.size, orientation: req.page.orientation });
      return { ok: true };
    } catch (err) {
      return { ok: false, reason: err instanceof Error ? err.message : String(err) };
    }
  },
  printPreview: async () => {
    throw new Error("Preview isn't available on Android.");
  },
  listPrinters: async () => [],
  printViaPdf: async (req) => {
    await AsdNative.print({ name: req.suggestedName?.replace(/\.[^.]+$/, "") || "A.S.D Excel", size: req.page.size, orientation: req.page.orientation });
    return "";
  },
  pickImage: async () => {
    const f = await pickFile("image/*");
    return f ? { name: f.name, dataUrl: await readAsDataUrl(f) } : null;
  },
  getSettings: () => settings.getSettings(),
  setSettings: (patch) => settings.updateSettings(patch),
  setApiKey: async (provider, key) => {
    await settings.setApiKey(provider, key);
    return settings.getSettings();
  },
  listModels: (provider, opts) => listModels(provider, opts ?? {}),
  pullOllamaModel: async (model, url) => {
    try {
      await pullOllamaModel(model, url, (p) => pullEvents.emit(p));
    } catch (err) {
      pullEvents.emit({ model, status: "error", error: err instanceof Error ? err.message : String(err), done: true });
    }
  },
  onOllamaPull: (cb) => pullEvents.on(cb),
  checkForUpdates,
  installUpdate: () => {},
  onUpdateStatus: (cb) => updateEvents.on(cb),
  appVersion: async () => {
    try {
      return (await App.getInfo()).version;
    } catch {
      return __APP_VERSION__;
    }
  },
  aiStart,
  aiCancel: (id) => aiRuns.get(id)?.abort(),
  onAiEvent: (cb) => aiEvents.on(cb),
  onMenu: () => () => {},
  onOpenPath: (cb) => openPathEvents.on(cb),
  setDirty: () => {},
  confirmDiscard: async () => {
    const d = openDialog("Save changes?", h("p", {}, "Do you want to save your changes first?"), [
      { label: "Cancel", value: "cancel" },
      { label: "Don't save", value: "discard" },
      { label: "Save", value: "save", primary: true },
    ], { width: 360 });
    const v = await d.result;
    return v === "save" || v === "discard" ? v : "cancel";
  },
  addRecent: (p) => settings.addRecent(p),
  getRecent: () => settings.getRecent(),
  closeWindow: () => void App.exitApp(),
  writeRecovery,
  readRecovery,
  addVersion,
  listVersions,
  getVersion,
  toggleFullscreen: () => {
    statusBarHidden = !statusBarHidden;
    (statusBarHidden ? StatusBar.hide() : StatusBar.show()).catch(() => {});
  },
  pathForFile: () => "",
  openExternal: (url) => void AsdNative.openUrl({ url }).catch(() => window.open(url, "_blank")),
  shareFile,
};

/** Files opened from other apps ("Open with A.S.D Excel", or tapping an attachment). */
export function wireOpenWith() {
  App.addListener("appUrlOpen", ({ url }) => {
    if (/^(content|file):/i.test(url)) openPathEvents.emit(url);
  });
}

export async function openLaunchFile() {
  try {
    const r = await App.getLaunchUrl();
    if (r?.url && /^(content|file):/i.test(r.url)) openPathEvents.emit(r.url);
  } catch {
    /* started from the launcher */
  }
}
