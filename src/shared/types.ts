// Types shared by the main process, the preload bridge and the renderer.
import type { ModelInfo } from "./providers";

import type { BookFormat, SaveFormat } from "./formats";
export type { BookFormat, SaveFormat } from "./formats";
export type ExportFormat = SaveFormat | "pdf";

export interface OpenedFile {
  path: string;
  name: string;
  format: BookFormat;
  /** UTF-8 text for CSV and tab-separated files; base64 bytes for the rest. */
  data: string;
  encoding: "base64" | "utf8";
}

export interface SaveRequest {
  /** Existing path to overwrite; omitted or null asks with a Save As dialog. */
  path?: string | null;
  suggestedName?: string;
  format: SaveFormat;
  data: string;
  encoding: "base64" | "utf8";
}

export interface SaveResult {
  path: string;
  name: string;
  format: SaveFormat;
}

export interface VersionInfo {
  id: string;
  date: string;
  size: number;
}

export type PaperSize = "A4" | "A3" | "Letter" | "Legal" | "A5";

export interface PageSetup {
  size: PaperSize;
  orientation: "portrait" | "landscape";
  /** Margins in millimetres. */
  margins: { top: number; right: number; bottom: number; left: number };
}

export interface PdfRequest {
  suggestedName?: string;
  page: PageSetup;
  title?: string;
  pageNumbers: boolean;
}

export interface PrintRequest {
  page: PageSetup;
  /** Printer name; empty means show the Windows print dialog. */
  deviceName?: string;
  copies?: number;
  showDialog?: boolean;
  pageRanges?: { from: number; to: number }[];
}

export type PrintResult = { ok: true } | { ok: false; reason: string };

export interface PrinterInfo {
  name: string;
  displayName: string;
  isDefault: boolean;
}

export interface AiSettings {
  /** Provider id from shared/providers.ts. */
  provider: string;
  /** Chosen model for each provider. */
  models: Record<string, string>;
  /** Address overrides for local and custom providers. */
  urls: Record<string, string>;
  /** Only list free models where the provider says which are free. */
  freeOnly: boolean;
  /** Which providers have a saved key (the keys themselves never reach the renderer). */
  keys: Record<string, boolean>;
}

export interface OllamaPullProgress {
  model: string;
  status: string;
  /** 0–1 when known. */
  progress?: number;
  done?: boolean;
  error?: string;
}

export interface UpdateStatus {
  state: "idle" | "checking" | "none" | "available" | "downloading" | "ready" | "error" | "portable";
  version?: string;
  progress?: number;
  message?: string;
  url?: string;
}

export interface AppSettings {
  ai: AiSettings;
  authorName: string;
  autosave: boolean;
  darkMode: boolean;
  /** Font for new workbooks. */
  defaultFont: string;
  defaultFontSize: number;
  /** Currency symbol used by the currency and accounting formats. */
  currencySymbol: string;
  defaultPage: PageSetup;
}

export interface AiRequest {
  id: string;
  /** System instructions for the assistant. */
  system: string;
  /** The user's request, including any data from the sheet. */
  prompt: string;
}

export type AiEvent =
  | { id: string; type: "text"; text: string }
  | { id: string; type: "done" }
  | { id: string; type: "error"; message: string };

export type MenuCommand = "saveAndClose";

export interface Api {
  platform: string;
  openFile(path?: string): Promise<OpenedFile | null>;
  saveFile(req: SaveRequest): Promise<SaveResult | null>;
  /** Asks where to save and in which format (the Save As window). */
  pickSavePath(req: { suggestedName: string; format: SaveFormat; formats: SaveFormat[] }): Promise<{ path: string; format: SaveFormat } | null>;
  exportPdf(req: PdfRequest): Promise<string | null>;
  print(req: PrintRequest): Promise<PrintResult>;
  printPreview(req: PdfRequest): Promise<string>;
  listPrinters(): Promise<PrinterInfo[]>;
  printViaPdf(req: PdfRequest): Promise<string>;
  pickImage(): Promise<{ name: string; dataUrl: string } | null>;
  getSettings(): Promise<AppSettings>;
  setSettings(patch: Partial<Omit<AppSettings, "ai">> & { ai?: Partial<AiSettings> }): Promise<AppSettings>;
  setApiKey(provider: string, key: string | null): Promise<AppSettings>;
  listModels(provider: string, opts?: { url?: string; freeOnly?: boolean }): Promise<ModelInfo[]>;
  pullOllamaModel(model: string, url?: string): Promise<void>;
  onOllamaPull(cb: (p: OllamaPullProgress) => void): () => void;
  checkForUpdates(manual: boolean): Promise<UpdateStatus>;
  installUpdate(): void;
  onUpdateStatus(cb: (s: UpdateStatus) => void): () => void;
  appVersion(): Promise<string>;
  aiStart(req: AiRequest): void;
  aiCancel(id: string): void;
  onAiEvent(cb: (e: AiEvent) => void): () => void;
  onMenu(cb: (cmd: MenuCommand) => void): () => void;
  onOpenPath(cb: (path: string) => void): () => void;
  setDirty(dirty: boolean, title: string): void;
  confirmDiscard(): Promise<"save" | "discard" | "cancel">;
  addRecent(path: string): Promise<string[]>;
  getRecent(): Promise<string[]>;
  closeWindow(): void;
  writeRecovery(json: string | null): Promise<void>;
  readRecovery(): Promise<string | null>;
  addVersion(key: string, json: string): Promise<void>;
  listVersions(key: string): Promise<VersionInfo[]>;
  getVersion(key: string, id: string): Promise<string | null>;
  toggleFullscreen(): void;
  pathForFile(file: File): string;
  openExternal(url: string): void;
  /** Android only: sends a copy of a file to another app with the share sheet. */
  shareFile?(name: string, data: string, encoding: "base64" | "utf8"): Promise<void>;
}
