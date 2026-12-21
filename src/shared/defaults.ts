// Default settings shared by the Windows app and the Android app.
import type { AppSettings, AiSettings } from "./types";
import { PROVIDERS } from "./providers";

/** Settings as stored: which providers have keys is worked out when they are read. */
export type StoredSettings = Omit<AppSettings, "ai"> & { ai: Omit<AiSettings, "keys"> };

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

/** Fills in any settings missing from a stored copy (e.g. ones added in a later version). */
export function mergeStored(raw: Partial<StoredSettings> | null | undefined): StoredSettings {
  if (!raw || typeof raw !== "object") return structuredClone(DEFAULT_SETTINGS);
  const ai = (raw.ai ?? {}) as Partial<StoredSettings["ai"]>;
  return {
    ...DEFAULT_SETTINGS,
    ...raw,
    ai: { ...DEFAULT_SETTINGS.ai, ...ai, models: { ...DEFAULT_SETTINGS.ai.models, ...(ai.models ?? {}) } },
    defaultPage: { ...DEFAULT_SETTINGS.defaultPage, ...(raw.defaultPage ?? {}) },
  };
}
