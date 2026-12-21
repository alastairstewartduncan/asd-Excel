// Settings and API keys on Android, kept in the app's private storage (Capacitor Preferences).
// Same exports as src/main/settings.ts, so the shared AI code (src/main/ai.ts) can use either.
import { Preferences } from "@capacitor/preferences";
import type { AppSettings, AiSettings } from "../shared/types";
import { PROVIDERS } from "../shared/providers";
import { DEFAULT_SETTINGS, mergeStored, type StoredSettings } from "../shared/defaults";

export { DEFAULT_SETTINGS };

const SETTINGS = "settings";
const KEYS = "api-keys";
const RECENT = "recent";

let cache: StoredSettings | null = null;
let keysCache: Record<string, string> | null = null;

async function readJson<T>(key: string): Promise<T | null> {
  try {
    const { value } = await Preferences.get({ key });
    return value ? (JSON.parse(value) as T) : null;
  } catch {
    return null;
  }
}

async function writeJson(key: string, value: unknown) {
  await Preferences.set({ key, value: JSON.stringify(value) });
}

async function readStored(): Promise<StoredSettings> {
  if (!cache) cache = mergeStored(await readJson<StoredSettings>(SETTINGS));
  return cache;
}

async function readKeys(): Promise<Record<string, string>> {
  if (!keysCache) keysCache = (await readJson<Record<string, string>>(KEYS)) ?? {};
  return keysCache;
}

export async function getSettings(): Promise<AppSettings> {
  const s = await readStored();
  const keys = await readKeys();
  const has: Record<string, boolean> = {};
  for (const p of PROVIDERS) has[p.id] = !!keys[p.id];
  return { ...s, ai: { ...s.ai, keys: has } };
}

export async function updateSettings(patch: Partial<Omit<AppSettings, "ai">> & { ai?: Partial<AiSettings> }): Promise<AppSettings> {
  const current = await readStored();
  const { keys: _ignored, ...aiPatch } = patch.ai ?? {};
  cache = { ...current, ...patch, ai: { ...current.ai, ...aiPatch } } as StoredSettings;
  await writeJson(SETTINGS, cache);
  return getSettings();
}

export async function getApiKey(provider: string): Promise<string | null> {
  return (await readKeys())[provider] ?? null;
}

export async function setApiKey(provider: string, key: string | null): Promise<void> {
  const keys = { ...(await readKeys()) };
  if (key && key.trim()) keys[provider] = key.trim();
  else delete keys[provider];
  keysCache = keys;
  await writeJson(KEYS, keys);
}

export async function getRecent(): Promise<string[]> {
  const list = await readJson<unknown>(RECENT);
  return Array.isArray(list) ? list.filter((p): p is string => typeof p === "string").slice(0, 10) : [];
}

export async function addRecent(p: string): Promise<string[]> {
  if (!p) return getRecent();
  const list = [p, ...(await getRecent()).filter((x) => x !== p)].slice(0, 10);
  await writeJson(RECENT, list);
  return list;
}
