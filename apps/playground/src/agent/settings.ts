import type {
  AgentHarnessId,
  AgentModelConfig,
  AgentOpenAIApi,
  AgentProviderId,
} from "./types";

/**
 * What the user chooses in the assistant's settings, and where it is kept.
 *
 * The playground has no server of its own, so the key the user pastes stays
 * in their browser and requests go straight from the page to the provider.
 */

export interface HarnessInfo {
  id: AgentHarnessId;
  label: string;
  /** The package doing the work, for people who want to look it up. */
  packageName: string;
  description: string;
  /** The providers this harness can talk to, the default one first. */
  providers: readonly AgentProviderId[];
}

export const HARNESSES: readonly HarnessInfo[] = [
  {
    id: "ai-sdk",
    label: "Vercel AI SDK",
    packageName: "ai",
    description: "streamText with tools. Works with every provider here.",
    providers: ["anthropic", "openai", "google"],
  },
  {
    id: "anthropic-sdk",
    label: "Claude SDK",
    packageName: "@anthropic-ai/sdk",
    description: "Anthropic's own SDK, calling the Messages API directly.",
    providers: ["anthropic"],
  },
  {
    id: "openai-sdk",
    label: "OpenAI SDK",
    packageName: "openai",
    description:
      "OpenAI's own SDK: the Responses API, or Chat Completions for compatible servers.",
    providers: ["openai"],
  },
];

export interface ModelInfo {
  id: string;
  label: string;
  note?: string;
}

export interface ProviderInfo {
  id: AgentProviderId;
  label: string;
  keyPlaceholder: string;
  /** Where a key for this provider is made. */
  keysUrl: string;
  /** Suggestions only: any model id the provider accepts can be typed in. */
  models: readonly ModelInfo[];
}

export const PROVIDERS: Record<AgentProviderId, ProviderInfo> = {
  anthropic: {
    id: "anthropic",
    label: "Anthropic",
    keyPlaceholder: "sk-ant-…",
    keysUrl: "https://console.anthropic.com/settings/keys",
    models: [
      { id: "claude-opus-5-5", label: "Claude Opus 5.5" },
      { id: "claude-sonnet-5-5", label: "Claude Sonnet 5.5", note: "Faster" },
      { id: "claude-haiku-5-5", label: "Claude Haiku 5.5", note: "Fastest" },
      { id: "claude-fable-5-2", label: "Claude Fable 5.2", note: "Most capable" },
    ],
  },
  openai: {
    id: "openai",
    label: "OpenAI",
    keyPlaceholder: "sk-…",
    keysUrl: "https://platform.openai.com/api-keys",
    models: [
      { id: "gpt-6.2-sol", label: "GPT-6.2 Sol" },
      { id: "gpt-6.2-astra", label: "GPT-6.2 Astra", note: "Most capable" },
      { id: "gpt-6.1-terra", label: "GPT-6.1 Terra", note: "Faster" },
      { id: "gpt-6-luna", label: "GPT-6 Luna", note: "Most efficient" },
    ],
  },
  google: {
    id: "google",
    label: "Google Gemini",
    keyPlaceholder: "AIza…",
    keysUrl: "https://aistudio.google.com/apikey",
    models: [
      { id: "gemini-4-neon", label: "Gemini 4 Neon" },
      { id: "gemini-4-carbon", label: "Gemini 4 Carbon", note: "Most capable" },
      { id: "gemini-4-hydrogen", label: "Gemini 4 Hydrogen", note: "Efficient" },
    ],
  },
};

export const PROVIDER_IDS = Object.keys(PROVIDERS) as AgentProviderId[];

export function harnessInfo(id: AgentHarnessId): HarnessInfo {
  return HARNESSES.find((harness) => harness.id === id) ?? HARNESSES[0]!;
}

export interface AgentSettings {
  harness: AgentHarnessId;
  provider: AgentProviderId;
  /** The model chosen for each provider, so switching back keeps the choice. */
  models: Record<AgentProviderId, string>;
  /** A custom API address per provider. Empty means the provider's own. */
  baseURLs: Record<AgentProviderId, string>;
  /**
   * Which of OpenAI's APIs to speak. "auto" lets the address decide:
   * Responses at OpenAI's own, Chat Completions at a custom one.
   */
  openaiApi: "auto" | AgentOpenAIApi;
  /** Keep keys after the browser is closed. Otherwise only for this tab. */
  rememberKeys: boolean;
  /** Show paragraphs in the document while the assistant is writing them. */
  streamEdits: boolean;
  /**
   * Scroll the document to each change as the assistant makes it. Off by
   * default: the page then only moves when the user moves it.
   */
  followEdits: boolean;
}

export const DEFAULT_SETTINGS: AgentSettings = {
  harness: "ai-sdk",
  provider: "anthropic",
  models: {
    anthropic: PROVIDERS.anthropic.models[0]?.id ?? "",
    openai: PROVIDERS.openai.models[0]?.id ?? "",
    google: PROVIDERS.google.models[0]?.id ?? "",
  },
  baseURLs: { anthropic: "", openai: "", google: "" },
  openaiApi: "auto",
  rememberKeys: false,
  streamEdits: true,
  followEdits: false,
};

const SETTINGS_KEY = "react-docx-playground.agent.settings";
const KEY_PREFIX = "react-docx-playground.agent.key.";

function storage(kind: "local" | "session"): Storage | undefined {
  try {
    return kind === "local" ? window.localStorage : window.sessionStorage;
  } catch {
    // Storage can be switched off altogether. The panel then keeps what it is
    // given for as long as the page is open.
    return undefined;
  }
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function perProvider(
  stored: unknown,
  fallback: Record<AgentProviderId, string>,
  // An empty address means the provider's own. An empty model id means only
  // that none was chosen yet, so the suggestion stands in for it.
  keepEmpty: boolean
): Record<AgentProviderId, string> {
  const result = { ...fallback };
  if (isRecord(stored)) {
    for (const provider of PROVIDER_IDS) {
      const value = stored[provider];
      if (typeof value === "string" && (keepEmpty || value.trim())) {
        result[provider] = value;
      }
    }
  }
  return result;
}

/** Makes settings that hold together: a provider its harness can talk to. */
export function normalizeSettings(settings: AgentSettings): AgentSettings {
  const harness = harnessInfo(settings.harness);
  const provider = harness.providers.includes(settings.provider)
    ? settings.provider
    : harness.providers[0]!;
  return harness.id === settings.harness && provider === settings.provider
    ? settings
    : { ...settings, harness: harness.id, provider };
}

export function loadSettings(): AgentSettings {
  let stored: unknown;
  try {
    stored = JSON.parse(storage("local")?.getItem(SETTINGS_KEY) ?? "null");
  } catch {
    stored = undefined;
  }
  if (!isRecord(stored)) {
    return DEFAULT_SETTINGS;
  }
  return normalizeSettings({
    harness: HARNESSES.some((harness) => harness.id === stored.harness)
      ? (stored.harness as AgentHarnessId)
      : DEFAULT_SETTINGS.harness,
    provider: PROVIDER_IDS.includes(stored.provider as AgentProviderId)
      ? (stored.provider as AgentProviderId)
      : DEFAULT_SETTINGS.provider,
    models: perProvider(stored.models, DEFAULT_SETTINGS.models, false),
    baseURLs: perProvider(stored.baseURLs, DEFAULT_SETTINGS.baseURLs, true),
    openaiApi:
      stored.openaiApi === "responses" || stored.openaiApi === "chat"
        ? stored.openaiApi
        : "auto",
    rememberKeys: stored.rememberKeys === true,
    streamEdits: stored.streamEdits !== false,
    followEdits: stored.followEdits === true,
  });
}

/** Saves everything except the keys, which are kept apart. */
export function saveSettings(settings: AgentSettings): void {
  try {
    storage("local")?.setItem(SETTINGS_KEY, JSON.stringify(settings));
  } catch {
    // Full or switched off: the settings last as long as the page.
  }
}

export type AgentKeys = Record<AgentProviderId, string>;

export function loadKeys(): AgentKeys {
  const keys: AgentKeys = { anthropic: "", openai: "", google: "" };
  for (const provider of PROVIDER_IDS) {
    try {
      keys[provider] =
        storage("session")?.getItem(KEY_PREFIX + provider) ??
        storage("local")?.getItem(KEY_PREFIX + provider) ??
        "";
    } catch {
      keys[provider] = "";
    }
  }
  return keys;
}

/**
 * Keeps a key in this browser: for this tab only, or until it is forgotten
 * when `remember` is set. An empty key forgets it in both places.
 */
export function saveKey(
  provider: AgentProviderId,
  key: string,
  remember: boolean
): void {
  const name = KEY_PREFIX + provider;
  try {
    if (key) {
      storage("session")?.setItem(name, key);
    } else {
      storage("session")?.removeItem(name);
    }
    if (key && remember) {
      storage("local")?.setItem(name, key);
    } else {
      storage("local")?.removeItem(name);
    }
  } catch {
    // Nothing to do: the key stays in memory for this page.
  }
}

/** Applies a change of "remember keys" to the keys already held. */
export function rememberKeys(keys: AgentKeys, remember: boolean): void {
  for (const provider of PROVIDER_IDS) {
    saveKey(provider, keys[provider], remember);
  }
}

export function modelConfig(
  settings: AgentSettings,
  keys: AgentKeys
): AgentModelConfig {
  const baseURL = settings.baseURLs[settings.provider].trim();
  return {
    harness: settings.harness,
    provider: settings.provider,
    model: settings.models[settings.provider].trim(),
    apiKey: keys[settings.provider].trim(),
    ...(baseURL ? { baseURL } : {}),
    ...(settings.provider === "openai" && settings.openaiApi !== "auto"
      ? { openaiApi: settings.openaiApi }
      : {}),
  };
}

/** The name to show for a model id: its label, or the id itself. */
export function modelLabel(provider: AgentProviderId, model: string): string {
  return (
    PROVIDERS[provider].models.find((entry) => entry.id === model)?.label ??
    model
  );
}
