// Updates from GitHub releases. Installed copies download new versions in the
// background and install them on restart; the portable app can only point the
// user at the download page.
import { app, BrowserWindow } from "electron";
import { autoUpdater } from "electron-updater";
import type { UpdateStatus } from "../shared/types";

const RELEASES_URL = "https://github.com/alastairstewartduncan/asd-Excel/releases/latest";
const LATEST_API = "https://api.github.com/repos/alastairstewartduncan/asd-Excel/releases/latest";

let status: UpdateStatus = { state: "idle" };
let getWin: () => BrowserWindow | null = () => null;
let wired = false;

const isPortable = () => !!process.env.PORTABLE_EXECUTABLE_DIR;

function publish(next: UpdateStatus) {
  status = next;
  const w = getWin();
  if (w && !w.isDestroyed()) w.webContents.send("update:status", status);
}

function wire() {
  if (wired) return;
  wired = true;
  autoUpdater.autoDownload = true;
  autoUpdater.autoInstallOnAppQuit = true;
  autoUpdater.on("checking-for-update", () => publish({ state: "checking" }));
  autoUpdater.on("update-not-available", () => publish({ state: "none", version: app.getVersion() }));
  autoUpdater.on("update-available", (info) => publish({ state: "downloading", version: info.version, progress: 0 }));
  autoUpdater.on("download-progress", (p) => publish({ state: "downloading", version: status.version, progress: p.percent / 100 }));
  autoUpdater.on("update-downloaded", (info) => publish({ state: "ready", version: info.version }));
  autoUpdater.on("error", (err) => publish({ state: "error", message: err?.message ?? String(err), url: RELEASES_URL }));
}

/** Compares dotted version numbers: true when a is newer than b. */
export function isNewer(a: string, b: string): boolean {
  const pa = a.replace(/^v/, "").split(/[.-]/).map((x) => parseInt(x, 10) || 0);
  const pb = b.replace(/^v/, "").split(/[.-]/).map((x) => parseInt(x, 10) || 0);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    if ((pa[i] ?? 0) !== (pb[i] ?? 0)) return (pa[i] ?? 0) > (pb[i] ?? 0);
  }
  return false;
}

async function checkPortable(): Promise<UpdateStatus> {
  publish({ state: "checking" });
  try {
    const res = await fetch(LATEST_API, { headers: { Accept: "application/vnd.github+json" }, signal: AbortSignal.timeout(10000) });
    if (!res.ok) throw new Error(`GitHub returned ${res.status}`);
    const body = (await res.json()) as { tag_name?: string; html_url?: string };
    const latest = (body.tag_name ?? "").replace(/^v/, "");
    if (latest && isNewer(latest, app.getVersion())) publish({ state: "portable", version: latest, url: body.html_url || RELEASES_URL });
    else publish({ state: "none", version: app.getVersion() });
  } catch (err) {
    publish({ state: "error", message: err instanceof Error ? err.message : String(err), url: RELEASES_URL });
  }
  return status;
}

export async function checkForUpdates(manual: boolean): Promise<UpdateStatus> {
  if (process.env.ASD_E2E_DIR) return { state: "none", version: app.getVersion() };
  if (!app.isPackaged) {
    if (manual) publish({ state: "none", version: app.getVersion(), message: "Updates are only checked in the installed app." });
    return status;
  }
  if (isPortable()) return checkPortable();
  if (status.state === "downloading" || status.state === "ready") return status;
  wire();
  try {
    await autoUpdater.checkForUpdates();
  } catch (err) {
    publish({ state: "error", message: err instanceof Error ? err.message : String(err), url: RELEASES_URL });
  }
  return status;
}

export function installUpdate() {
  if (status.state === "ready") autoUpdater.quitAndInstall(false, true);
}

export function initUpdater(win: () => BrowserWindow | null) {
  getWin = win;
  // Check shortly after start-up, then every 6 hours.
  setTimeout(() => void checkForUpdates(false), 8000);
  setInterval(() => void checkForUpdates(false), 6 * 60 * 60 * 1000);
}
