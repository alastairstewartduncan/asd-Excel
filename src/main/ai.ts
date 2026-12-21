// AI text generation. Runs in the main process so API keys stay out of the page.
// Claude uses the Anthropic SDK; Ollama uses its own API; every other provider
// speaks the OpenAI-compatible chat completions API.
import Anthropic from "@anthropic-ai/sdk";
import type { AiRequest, OllamaPullProgress } from "../shared/types";
import { providerById, type ModelInfo, type ProviderInfo } from "../shared/providers";
import { getApiKey, getSettings } from "./settings";

// The Android app runs this file in its web view, where the key stays on the phone.
const IN_BROWSER = typeof window !== "undefined";

// Claude models that accept server-side refusal fallbacks.
const FALLBACK_MODELS = new Set(["claude-opus-5-5", "claude-sonnet-5-5"]);

export class AiError extends Error {
  constructor(message: string, public status?: number) {
    super(message);
    this.name = "AiError";
  }
}

function baseUrlFor(p: ProviderInfo, urls: Record<string, string>, override?: string): string {
  return (override || urls[p.id] || p.baseUrl).trim().replace(/\/+$/, "");
}

export async function streamAi(req: AiRequest, signal: AbortSignal, onText: (text: string) => void): Promise<void> {
  const settings = await getSettings();
  const p = providerById(settings.ai.provider);
  const model = (settings.ai.models[p.id] || p.defaultModel || "").trim();
  if (!model) throw new AiError(`Choose a ${p.label} model in AI ▸ AI Settings first.`);
  const base = baseUrlFor(p, settings.ai.urls);
  if (!base) throw new AiError(`Enter the address for ${p.label} in AI ▸ AI Settings first.`);
  const key = await getApiKey(p.id);
  if (p.needsKey && !key) {
    throw new AiError(`No ${p.label} API key is saved. Open AI ▸ AI Settings to add one${p.free ? " (it's free to get)" : ""}, or pick a free provider.`);
  }
  if (p.kind === "anthropic") return streamClaude(req, key!, model, signal, onText);
  if (p.kind === "ollama") return streamOllama(req, base, model, signal, onText);
  return streamOpenAiCompatible(req, p, base, key, model, signal, onText);
}

async function streamClaude(req: AiRequest, apiKey: string, model: string, signal: AbortSignal, onText: (text: string) => void) {
  const client = new Anthropic({ apiKey, dangerouslyAllowBrowser: IN_BROWSER });
  const useFallback = FALLBACK_MODELS.has(model);
  const stream = client.beta.messages.stream(
    {
      model,
      max_tokens: 32000,
      // Writing help should feel quick; low effort keeps latency down.
      output_config: { effort: "low" },
      system: req.system,
      messages: [{ role: "user", content: req.prompt }],
      ...(useFallback ? { betas: ["server-side-fallback-2026-07-01"], fallbacks: "default" as const } : {}),
    },
    { signal },
  );
  for await (const event of stream) {
    if (event.type === "content_block_delta" && event.delta.type === "text_delta") onText(event.delta.text);
  }
  const final = await stream.finalMessage();
  if (final.stop_reason === "refusal") throw new AiError("The AI declined this request. Try rewording it.");
}

function authHeaders(p: ProviderInfo, key: string | null): Record<string, string> {
  const h: Record<string, string> = { "Content-Type": "application/json" };
  if (key) h.Authorization = `Bearer ${key}`;
  if (p.id === "openrouter") {
    h["HTTP-Referer"] = "https://github.com/alastairstewartduncan/asd-Excel";
    h["X-Title"] = "A.S.D Excel";
  }
  return h;
}

async function errorFrom(res: Response, p: ProviderInfo): Promise<AiError> {
  let detail = "";
  try {
    const body = await res.json();
    const e = Array.isArray(body) ? body[0]?.error : body?.error;
    detail = (typeof e === "string" ? e : e?.message) || body?.message || "";
  } catch {
    /* not JSON */
  }
  if (res.status === 401 || res.status === 403) return new AiError(`${p.label} rejected the API key. Check it in AI ▸ AI Settings.${detail ? ` (${detail})` : ""}`, res.status);
  if (res.status === 404) return new AiError(`${p.label} doesn't recognise that model.${detail ? ` (${detail})` : ""} Pick another in AI ▸ AI Settings.`, res.status);
  if (res.status === 429) return new AiError(`${p.label} says you've hit a rate or usage limit${detail ? ` (${detail})` : ""}. Wait a moment, or try another model.`, res.status);
  return new AiError(`${p.label} returned an error ${res.status}${detail ? `: ${detail}` : ""}.`, res.status);
}

/** Reads a streamed response line by line. */
async function* lines(res: Response): AsyncGenerator<string> {
  const reader = res.body!.getReader();
  const decoder = new TextDecoder();
  let buffer = "";
  for (;;) {
    const { value, done } = await reader.read();
    if (done) break;
    buffer += decoder.decode(value, { stream: true });
    let nl: number;
    while ((nl = buffer.indexOf("\n")) >= 0) {
      const line = buffer.slice(0, nl).trim();
      buffer = buffer.slice(nl + 1);
      if (line) yield line;
    }
  }
  if (buffer.trim()) yield buffer.trim();
}

async function streamOpenAiCompatible(
  req: AiRequest,
  p: ProviderInfo,
  base: string,
  key: string | null,
  model: string,
  signal: AbortSignal,
  onText: (text: string) => void,
) {
  let res: Response;
  try {
    res = await fetch(`${base}/chat/completions`, {
      method: "POST",
      headers: authHeaders(p, key),
      body: JSON.stringify({
        model,
        stream: true,
        messages: [
          { role: "system", content: req.system },
          { role: "user", content: req.prompt },
        ],
      }),
      signal,
    });
  } catch (err) {
    if (signal.aborted) throw err;
    throw new AiError(p.editableUrl ? `Couldn't reach ${p.label} at ${base}. Is it running?` : `Couldn't reach ${p.label}. Check your internet connection.`);
  }
  if (!res.ok || !res.body) throw await errorFrom(res, p);
  let sawText = false;
  let finish = "";
  for await (const line of lines(res)) {
    if (!line.startsWith("data:")) continue;
    const data = line.slice(5).trim();
    if (data === "[DONE]") break;
    let msg: { error?: { message?: string } | string; choices?: { delta?: { content?: string | null }; finish_reason?: string | null }[] };
    try {
      msg = JSON.parse(data);
    } catch {
      continue;
    }
    if (msg.error) throw new AiError(typeof msg.error === "string" ? msg.error : msg.error.message || "The AI service reported an error.");
    const choice = msg.choices?.[0];
    const text = choice?.delta?.content;
    if (text) {
      sawText = true;
      onText(text);
    }
    if (choice?.finish_reason) finish = choice.finish_reason;
  }
  if (!sawText && finish === "content_filter") throw new AiError("The AI declined this request. Try rewording it.");
}

async function streamOllama(req: AiRequest, baseUrl: string, model: string, signal: AbortSignal, onText: (text: string) => void) {
  let res: Response;
  try {
    res = await fetch(`${baseUrl}/api/chat`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        model,
        stream: true,
        messages: [
          { role: "system", content: req.system },
          { role: "user", content: req.prompt },
        ],
      }),
      signal,
    });
  } catch (err) {
    if (signal.aborted) throw err;
    throw new AiError(`Couldn't reach Ollama at ${baseUrl}. Install it from ollama.com and make sure it's running.`);
  }
  if (res.status === 404) throw new AiError(`The model "${model}" isn't downloaded yet. Download it in AI ▸ AI Settings.`);
  if (!res.ok || !res.body) throw new AiError(`Ollama returned ${res.status}. Is Ollama running at ${baseUrl}?`);
  for await (const line of lines(res)) {
    const msg = JSON.parse(line);
    if (msg.error) throw new AiError(msg.error);
    if (msg.message?.content) onText(msg.message.content);
  }
}

// ---------- model lists ----------

// Models in OpenAI-style lists that can't write text.
const NON_CHAT = /embed|tts|whisper|transcri|dall-e|image|imagen|veo|audio|realtime|moderation|aqa|rerank|guard|vision-preview|search-preview|computer-use|sora|speech|ocr/i;

export async function listModels(providerId: string, opts: { url?: string; freeOnly?: boolean } = {}): Promise<ModelInfo[]> {
  const settings = await getSettings();
  const p = providerById(providerId);
  const base = baseUrlFor(p, settings.ai.urls, opts.url);
  const key = await getApiKey(p.id);
  const timeout = AbortSignal.timeout(10000);

  if (p.kind === "ollama") {
    const res = await fetch(`${base}/api/tags`, { signal: timeout }).catch(() => {
      throw new AiError(`Couldn't reach Ollama at ${base}. Install it from ollama.com and make sure it's running.`);
    });
    if (!res.ok) throw new AiError(`Ollama returned ${res.status}.`);
    const body = (await res.json()) as { models?: { name: string; size?: number }[] };
    return (body.models ?? []).map((m) => ({ id: m.name, label: m.size ? `${m.name} (${(m.size / 1e9).toFixed(1)} GB)` : m.name, free: true }));
  }

  if (p.needsKey && !key) throw new AiError(`Save a ${p.label} API key first, then load the models.`);

  if (p.kind === "anthropic") {
    const client = new Anthropic({ apiKey: key!, dangerouslyAllowBrowser: IN_BROWSER });
    const out: ModelInfo[] = [];
    for await (const m of client.models.list({ limit: 100 })) out.push({ id: m.id, label: m.display_name || m.id });
    return out;
  }

  if (!base) throw new AiError("Enter the service's address first.");
  const res = await fetch(`${base}/models`, { headers: authHeaders(p, key), signal: timeout }).catch(() => {
    throw new AiError(p.editableUrl ? `Couldn't reach ${p.label} at ${base}. Is it running?` : `Couldn't reach ${p.label}. Check your internet connection.`);
  });
  if (!res.ok) throw await errorFrom(res, p);
  const body = (await res.json()) as {
    data?: { id: string; name?: string; display_name?: string; pricing?: { prompt?: string; completion?: string }; architecture?: { output_modalities?: string[] } }[];
    models?: { name: string; displayName?: string; supportedGenerationMethods?: string[] }[];
  };
  let list: ModelInfo[] = (body.data ?? []).map((m) => {
    const id = m.id.replace(/^models\//, "");
    const free = p.id === "openrouter" ? id.endsWith(":free") || id === "openrouter/free" || (m.pricing?.prompt === "0" && m.pricing?.completion === "0") : p.free ? undefined : false;
    return { id, label: m.name || m.display_name || id, free };
  });
  if (!list.length && body.models) {
    list = body.models.map((m) => ({ id: m.name.replace(/^models\//, ""), label: m.displayName || m.name }));
  }
  list = list.filter((m) => !NON_CHAT.test(m.id));
  if (opts.freeOnly && p.id === "openrouter") list = list.filter((m) => m.free);
  list.sort((a, b) => Number(!!b.free) - Number(!!a.free) || (a.label ?? a.id).localeCompare(b.label ?? b.id));
  return list;
}

// ---------- Ollama downloads ----------

export async function pullOllamaModel(model: string, url: string | undefined, onProgress: (p: OllamaPullProgress) => void): Promise<void> {
  const settings = await getSettings();
  const base = baseUrlFor(providerById("ollama"), settings.ai.urls, url);
  const res = await fetch(`${base}/api/pull`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ model, stream: true }),
  }).catch(() => {
    throw new AiError(`Couldn't reach Ollama at ${base}. Install it from ollama.com and make sure it's running.`);
  });
  if (!res.ok || !res.body) throw new AiError(`Ollama returned ${res.status}.`);
  for await (const line of lines(res)) {
    const msg = JSON.parse(line) as { status?: string; total?: number; completed?: number; error?: string };
    if (msg.error) throw new AiError(msg.error);
    onProgress({ model, status: msg.status ?? "", progress: msg.total ? (msg.completed ?? 0) / msg.total : undefined });
  }
  onProgress({ model, status: "success", progress: 1, done: true });
}
