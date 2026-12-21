// Persistent settings in the user's AppData folder. API keys are encrypted with
// Windows DPAPI (Electron safeStorage) and never sent to the renderer.
import { app, safeStorage } from "electron";
import { promises as fs } from "node:fs";
import path from "node:path";
import type { AppSettings, AiSettings } from "../shared/types";
import { PROVIDERS } from "../shared/providers";

type StoredSettings = Omit<AppSettings, "ai"> & { ai: Omit<AiSettings, "keys"> };

export const DEFAULT_SETTINGS: StoredSettings = {
  ai: {
    provider: "anthropic",
    models: Object.fromEntries(PROVIDERS.map((p) => [p.id, p.defaultModel])),
    urls: {},
    freeOnly: false,
  },
  authorName: "",
  autosave: true,
  darkMode: false,
  defaultFont: "Aptos Narrow",
  defaultFontSize: 11,
  currencySymbol: "£",
  defaultPage: {
    size: "A4",
    orientation: "portrait",
    margins: { top: 19.1, right: 17.8, bottom: 19.1, left: 17.8 },
  },
};

const settingsFile = () => path.join(app.getPath("userData"), "settings.json");
const keysFile = () => path.join(app.getPath("userData"), "api-keys.bin");
const recentFile = () => path.join(app.getPath("userData"), "recent.json");

let cache: StoredSettings | null = null;

async function readStored(): Promise<StoredSettings> {
  if (cache) return cache;
  try {
    const raw = JSON.parse(await fs.readFile(settingsFile(), "utf8"));
    raw.ai = raw.ai ?? {};
    cache = {
      ...DEFAULT_SETTINGS,
      ...raw,
      ai: { ...DEFAULT_SETTINGS.ai, ...raw.ai, models: { ...DEFAULT_SETTINGS.ai.models, ...(raw.ai.models ?? {}) } },
      defaultPage: { ...DEFAULT_SETTINGS.defaultPage, ...(raw.defaultPage ?? {}) },
    };
  } catch {
    cache = structuredClone(DEFAULT_SETTINGS);
  }
  return cache!;
}

export async function getSettings(): Promise<AppSettings> {
  const s = await readStored();
  const keys = await readKeys();
  const has: Record<string, boolean> = {};
  for (const p of PROVIDERS) has[p.id] = !!keys[p.id] || (p.id === "anthropic" && !!process.env.ANTHROPIC_API_KEY);
  return { ...s, ai: { ...s.ai, keys: has } };
}

export async function updateSettings(
  patch: Partial<Omit<AppSettings, "ai">> & { ai?: Partial<AiSettings> },
): Promise<AppSettings> {
  const current = await readStored();
  const { keys: _ignored, ...aiPatch } = patch.ai ?? {};
  const next: StoredSettings = {
    ...current,
    ...patch,
    ai: { ...current.ai, ...aiPatch },
  } as StoredSettings;
  cache = next;
  await fs.mkdir(path.dirname(settingsFile()), { recursive: true });
  await fs.writeFile(settingsFile(), JSON.stringify(next, null, 2), "utf8");
  return getSettings();
}

let keysCache: Record<string, string> | null = null;

async function readKeys(): Promise<Record<string, string>> {
  if (keysCache) return keysCache;
  let keys: Record<string, string> = {};
  try {
    if (safeStorage.isEncryptionAvailable()) keys = JSON.parse(safeStorage.decryptString(await fs.readFile(keysFile())));
  } catch {
    /* no keys saved yet */
  }
  keysCache = keys;
  return keys;
}

export async function getApiKey(provider: string): Promise<string | null> {
  const keys = await readKeys();
  if (keys[provider]) return keys[provider];
  if (provider === "anthropic" && process.env.ANTHROPIC_API_KEY) return process.env.ANTHROPIC_API_KEY;
  return null;
}

export async function setApiKey(provider: string, key: string | null): Promise<void> {
  const keys = { ...(await readKeys()) };
  if (key && key.trim()) keys[provider] = key.trim();
  else delete keys[provider];
  keysCache = keys;
  // Without secure storage (never the case on Windows) keys last until the app closes.
  if (!safeStorage.isEncryptionAvailable()) return;
  await fs.mkdir(path.dirname(keysFile()), { recursive: true });
  await fs.writeFile(keysFile(), safeStorage.encryptString(JSON.stringify(keys)));
  keysCache = keys;
}

export async function getRecent(): Promise<string[]> {
  try {
    const list = JSON.parse(await fs.readFile(recentFile(), "utf8"));
    return Array.isArray(list) ? list.filter((p) => typeof p === "string").slice(0, 10) : [];
  } catch {
    return [];
  }
}

export async function addRecent(p: string): Promise<string[]> {
  const list = [p, ...(await getRecent()).filter((x) => x !== p)].slice(0, 10);
  await fs.mkdir(path.dirname(recentFile()), { recursive: true });
  await fs.writeFile(recentFile(), JSON.stringify(list), "utf8");
  if (process.platform === "win32") app.addRecentDocument(p);
  return list;
}
