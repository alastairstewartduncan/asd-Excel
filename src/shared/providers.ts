// The AI services the app can use. Every provider except Anthropic and Ollama speaks the
// OpenAI-compatible chat completions API, so one client covers them all.

export type ProviderKind = "anthropic" | "openai" | "ollama";

export interface ProviderInfo {
  id: string;
  label: string;
  kind: ProviderKind;
  /** Default API base URL (OpenAI-compatible ones end in /v1 or similar). */
  baseUrl: string;
  /** Whether the user can change the address (local servers and "custom"). */
  editableUrl?: boolean;
  needsKey: boolean;
  /** Where to get a key. */
  keyUrl?: string;
  keyPlaceholder?: string;
  /** One line on cost, shown in settings. */
  cost: string;
  /** Has a free option (free tier, free models, or runs locally). */
  free: boolean;
  /** Model used until the user picks one. */
  defaultModel: string;
  /** Suggestions shown before the live list is loaded. */
  suggested: { id: string; label?: string; free?: boolean }[];
  note?: string;
}

export const PROVIDERS: ProviderInfo[] = [
  {
    id: "anthropic",
    label: "Claude (Anthropic)",
    kind: "anthropic",
    baseUrl: "https://api.anthropic.com",
    needsKey: true,
    keyUrl: "https://console.anthropic.com/settings/keys",
    keyPlaceholder: "sk-ant-…",
    cost: "Paid, pay as you go.",
    free: false,
    defaultModel: "claude-opus-5-5",
    suggested: [
      { id: "claude-opus-5-5", label: "Claude Opus 5.5 (best quality)" },
      { id: "claude-sonnet-5-5", label: "Claude Sonnet 5.5 (faster)" },
      { id: "claude-haiku-5-5", label: "Claude Haiku 5.5 (fastest, cheapest)" },
    ],
  },
  {
    id: "openai",
    label: "OpenAI (ChatGPT models)",
    kind: "openai",
    baseUrl: "https://api.openai.com/v1",
    needsKey: true,
    keyUrl: "https://platform.openai.com/api-keys",
    keyPlaceholder: "sk-…",
    cost: "Paid, pay as you go.",
    free: false,
    defaultModel: "gpt-6.2-sol",
    suggested: [
      { id: "gpt-6.3-astra", label: "GPT-6.3 Astra (flagship)" },
      { id: "gpt-6.2-sol", label: "GPT-6.2 Sol (balanced)" },
      { id: "gpt-6-luna", label: "GPT-6 Luna (fast, cheapest)" },
    ],
  },
  {
    id: "gemini",
    label: "Google Gemini and Gemma",
    kind: "openai",
    baseUrl: "https://generativelanguage.googleapis.com/v1beta/openai",
    needsKey: true,
    keyUrl: "https://aistudio.google.com/apikey",
    keyPlaceholder: "AIza…",
    cost: "Free tier available (rate limited), no card needed.",
    free: true,
    defaultModel: "gemini-flash-latest",
    suggested: [
      { id: "gemini-flash-latest", label: "Gemini Flash (latest, free tier)", free: true },
      { id: "gemini-flash-lite-latest", label: "Gemini Flash-Lite (latest, free tier)", free: true },
      { id: "gemma-4-31b-it", label: "Gemma 4 31B (free)", free: true },
      { id: "gemma-4-26b-a4b-it", label: "Gemma 4 26B (free)", free: true },
    ],
    note: "Press Load models to see every Gemini and Gemma model your key can use.",
  },
  {
    id: "openrouter",
    label: "OpenRouter (hundreds of models, many free)",
    kind: "openai",
    baseUrl: "https://openrouter.ai/api/v1",
    needsKey: true,
    keyUrl: "https://openrouter.ai/keys",
    keyPlaceholder: "sk-or-…",
    cost: "Free models need only a free account. Others are pay as you go.",
    free: true,
    defaultModel: "openrouter/free",
    suggested: [
      { id: "openrouter/free", label: "Best available free model (automatic)", free: true },
      { id: "google/gemma-4-31b-it:free", label: "Gemma 4 31B (free)", free: true },
      { id: "google/gemma-4-26b-a4b-it:free", label: "Gemma 4 26B (free)", free: true },
    ],
    note: "Tick Free models only, then Load models, to see the current free list.",
  },
  {
    id: "groq",
    label: "Groq (very fast open models)",
    kind: "openai",
    baseUrl: "https://api.groq.com/openai/v1",
    needsKey: true,
    keyUrl: "https://console.groq.com/keys",
    keyPlaceholder: "gsk_…",
    cost: "Free tier available (rate limited).",
    free: true,
    defaultModel: "",
    suggested: [],
    note: "Press Load models to pick from Groq's current models.",
  },
  {
    id: "mistral",
    label: "Mistral AI",
    kind: "openai",
    baseUrl: "https://api.mistral.ai/v1",
    needsKey: true,
    keyUrl: "https://console.mistral.ai/api-keys",
    cost: "Free experiment plan available.",
    free: true,
    defaultModel: "mistral-small-latest",
    suggested: [
      { id: "mistral-small-latest", label: "Mistral Small (latest)" },
      { id: "mistral-medium-latest", label: "Mistral Medium (latest)" },
      { id: "mistral-large-latest", label: "Mistral Large (latest)" },
    ],
  },
  {
    id: "deepseek",
    label: "DeepSeek",
    kind: "openai",
    baseUrl: "https://api.deepseek.com/v1",
    needsKey: true,
    keyUrl: "https://platform.deepseek.com/api_keys",
    cost: "Paid, very low cost.",
    free: false,
    defaultModel: "deepseek-chat",
    suggested: [{ id: "deepseek-chat", label: "DeepSeek Chat" }],
  },
  {
    id: "xai",
    label: "xAI (Grok)",
    kind: "openai",
    baseUrl: "https://api.x.ai/v1",
    needsKey: true,
    keyUrl: "https://console.x.ai",
    cost: "Paid, pay as you go.",
    free: false,
    defaultModel: "",
    suggested: [],
    note: "Press Load models to pick from xAI's current models.",
  },
  {
    id: "ollama",
    label: "Ollama (free, runs on this PC)",
    kind: "ollama",
    baseUrl: "http://localhost:11434",
    editableUrl: true,
    needsKey: false,
    cost: "Free and private. Works offline once a model is downloaded.",
    free: true,
    defaultModel: "",
    suggested: [
      { id: "gemma3", label: "Gemma 3 (Google, 4B)", free: true },
      { id: "gemma3:12b", label: "Gemma 3 12B (needs 16 GB RAM)", free: true },
      { id: "llama3.2", label: "Llama 3.2 (Meta, 3B)", free: true },
      { id: "qwen3", label: "Qwen 3 (8B)", free: true },
      { id: "mistral", label: "Mistral 7B", free: true },
      { id: "phi4", label: "Phi-4 (Microsoft, 14B)", free: true },
    ],
    note: "Install Ollama from ollama.com, then download a model below.",
  },
  {
    id: "lmstudio",
    label: "LM Studio (free, runs on this PC)",
    kind: "openai",
    baseUrl: "http://localhost:1234/v1",
    editableUrl: true,
    needsKey: false,
    cost: "Free and private. Works offline.",
    free: true,
    defaultModel: "",
    suggested: [],
    note: "In LM Studio, load a model and start the local server (Developer tab), then press Load models.",
  },
  {
    id: "custom",
    label: "Other OpenAI-compatible service",
    kind: "openai",
    baseUrl: "",
    editableUrl: true,
    needsKey: false,
    keyPlaceholder: "Optional",
    cost: "Depends on the service.",
    free: false,
    defaultModel: "",
    suggested: [],
    note: "For Together, Fireworks, Perplexity, Azure OpenAI, Hugging Face, Jan, vLLM and others. Enter the address ending in /v1.",
  },
];

export const providerById = (id: string): ProviderInfo => PROVIDERS.find((p) => p.id === id) ?? PROVIDERS[0];

export interface ModelInfo {
  id: string;
  label?: string;
  free?: boolean;
}
