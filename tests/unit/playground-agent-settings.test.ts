import { afterEach, beforeEach, describe, expect, it } from "vitest";
import {
  DEFAULT_SETTINGS,
  HARNESSES,
  PROVIDERS,
  PROVIDER_IDS,
  loadKeys,
  loadSettings,
  modelConfig,
  modelLabel,
  normalizeSettings,
  rememberKeys,
  saveKey,
  saveSettings,
  type AgentSettings,
} from "../../apps/playground/src/agent/settings";

const SETTINGS_KEY = "react-docx-playground.agent.settings";
const KEY_PREFIX = "react-docx-playground.agent.key.";

/** A browser's storage, as much of it as the settings use. */
function memoryStorage(): Storage & { entries: Map<string, string> } {
  const entries = new Map<string, string>();
  return {
    entries,
    get length() {
      return entries.size;
    },
    clear: () => entries.clear(),
    getItem: (key) => entries.get(key) ?? null,
    key: (index) => [...entries.keys()][index] ?? null,
    removeItem: (key) => void entries.delete(key),
    setItem: (key, value) => void entries.set(key, value),
  };
}

let local: ReturnType<typeof memoryStorage>;
let session: ReturnType<typeof memoryStorage>;

function store(settings: unknown): void {
  local.setItem(SETTINGS_KEY, JSON.stringify(settings));
}

beforeEach(() => {
  local = memoryStorage();
  session = memoryStorage();
  (globalThis as { window?: unknown }).window = {
    localStorage: local,
    sessionStorage: session,
  };
});

afterEach(() => {
  delete (globalThis as { window?: unknown }).window;
});

describe("the assistant's settings", () => {
  it("starts with a model chosen for every provider", () => {
    expect(loadSettings()).toEqual(DEFAULT_SETTINGS);
    for (const provider of PROVIDER_IDS) {
      const model = DEFAULT_SETTINGS.models[provider];
      expect(model).toBe(PROVIDERS[provider].models[0]?.id);
      expect(model).toBeTruthy();
    }
    expect(DEFAULT_SETTINGS.openaiApi).toBe("auto");
  });

  it("offers every provider through at least one harness, the default first", () => {
    for (const provider of PROVIDER_IDS) {
      expect(
        HARNESSES.some((harness) => harness.providers.includes(provider))
      ).toBe(true);
    }
    expect(HARNESSES[0]?.id).toBe(DEFAULT_SETTINGS.harness);
    expect(HARNESSES[0]?.providers).toContain(DEFAULT_SETTINGS.provider);
  });

  it("comes back as it was saved", () => {
    const chosen: AgentSettings = {
      harness: "openai-sdk",
      provider: "openai",
      models: { anthropic: "a-model", openai: "o-model", google: "g-model" },
      baseURLs: { anthropic: "", openai: "http://localhost:1/v1", google: "" },
      openaiApi: "responses",
      rememberKeys: true,
      streamEdits: false,
      followEdits: true,
    };
    saveSettings(chosen);
    expect(loadSettings()).toEqual(chosen);
  });

  it("does not put a key in with the settings", () => {
    saveKey("openai", "sk-secret", true);
    saveSettings({ ...DEFAULT_SETTINGS, rememberKeys: true });
    expect(local.getItem(SETTINGS_KEY)).not.toContain("sk-secret");
  });

  it("fills in what a stored copy lacks or has wrong", () => {
    store({
      harness: "something-else",
      provider: "nobody",
      // Saved before there were suggestions for these two: nothing chosen.
      models: { anthropic: "my-claude", openai: "", google: "   " },
      baseURLs: { openai: "" },
      openaiApi: "telepathy",
      streamEdits: "yes",
    });
    expect(loadSettings()).toEqual({
      ...DEFAULT_SETTINGS,
      models: { ...DEFAULT_SETTINGS.models, anthropic: "my-claude" },
    });
  });

  it("survives a stored copy that is not what it should be", () => {
    local.setItem(SETTINGS_KEY, "{not json");
    expect(loadSettings()).toEqual(DEFAULT_SETTINGS);
    store(["a", "list"]);
    expect(loadSettings()).toEqual(DEFAULT_SETTINGS);
  });

  it("works where the browser gives no storage at all", () => {
    delete (globalThis as { window?: unknown }).window;
    expect(loadSettings()).toEqual(DEFAULT_SETTINGS);
    expect(loadKeys()).toEqual({ anthropic: "", openai: "", google: "" });
    expect(() => saveSettings(DEFAULT_SETTINGS)).not.toThrow();
    expect(() => saveKey("anthropic", "a-key", true)).not.toThrow();
  });

  it("moves to a provider the chosen harness can talk to", () => {
    expect(
      normalizeSettings({
        ...DEFAULT_SETTINGS,
        harness: "openai-sdk",
        provider: "anthropic",
      })
    ).toMatchObject({ harness: "openai-sdk", provider: "openai" });
    expect(
      normalizeSettings({
        ...DEFAULT_SETTINGS,
        harness: "anthropic-sdk",
        provider: "google",
      })
    ).toMatchObject({ harness: "anthropic-sdk", provider: "anthropic" });
    // The AI SDK talks to all of them, so the choice stands.
    const kept = { ...DEFAULT_SETTINGS, provider: "google" as const };
    expect(normalizeSettings(kept)).toBe(kept);
  });
});

describe("what a harness is given", () => {
  const keys = { anthropic: " a-key ", openai: "o-key", google: "" };

  it("is the chosen provider's model and key, tidied", () => {
    expect(
      modelConfig(
        {
          ...DEFAULT_SETTINGS,
          models: { ...DEFAULT_SETTINGS.models, anthropic: " my-claude " },
        },
        keys
      )
    ).toEqual({
      harness: "ai-sdk",
      provider: "anthropic",
      model: "my-claude",
      apiKey: "a-key",
    });
  });

  it("names a custom address only when there is one", () => {
    const settings: AgentSettings = {
      ...DEFAULT_SETTINGS,
      baseURLs: { anthropic: "  ", openai: "", google: " http://localhost:1 " },
    };
    expect(modelConfig(settings, keys)).not.toHaveProperty("baseURL");
    expect(
      modelConfig({ ...settings, provider: "google" }, keys)
    ).toMatchObject({ baseURL: "http://localhost:1", apiKey: "" });
  });

  it("names an OpenAI API only for OpenAI, and only when one was picked", () => {
    const openai: AgentSettings = {
      ...DEFAULT_SETTINGS,
      harness: "openai-sdk",
      provider: "openai",
    };
    expect(modelConfig(openai, keys)).not.toHaveProperty("openaiApi");
    expect(
      modelConfig({ ...openai, openaiApi: "responses" }, keys)
    ).toMatchObject({ openaiApi: "responses" });
    expect(modelConfig({ ...openai, openaiApi: "chat" }, keys)).toMatchObject({
      openaiApi: "chat",
    });
    expect(
      modelConfig({ ...DEFAULT_SETTINGS, openaiApi: "responses" }, keys)
    ).not.toHaveProperty("openaiApi");
  });

  it("shows a suggested model by its name and any other by its id", () => {
    const first = PROVIDERS.anthropic.models[0]!;
    expect(modelLabel("anthropic", first.id)).toBe(first.label);
    expect(modelLabel("anthropic", "a-model-of-my-own")).toBe(
      "a-model-of-my-own"
    );
  });
});

describe("the keys", () => {
  it("stay in the tab unless they are to be remembered", () => {
    saveKey("anthropic", "tab-only", false);
    expect(session.getItem(`${KEY_PREFIX}anthropic`)).toBe("tab-only");
    expect(local.getItem(`${KEY_PREFIX}anthropic`)).toBeNull();
    expect(loadKeys().anthropic).toBe("tab-only");

    saveKey("openai", "kept", true);
    expect(local.getItem(`${KEY_PREFIX}openai`)).toBe("kept");
    // A new tab has no session storage of its own yet.
    session.clear();
    expect(loadKeys()).toEqual({ anthropic: "", openai: "kept", google: "" });
  });

  it("are gone from both places once forgotten", () => {
    saveKey("google", "a-key", true);
    saveKey("google", "", true);
    expect(session.getItem(`${KEY_PREFIX}google`)).toBeNull();
    expect(local.getItem(`${KEY_PREFIX}google`)).toBeNull();
    expect(loadKeys().google).toBe("");
  });

  it("follow a change of mind about remembering them", () => {
    const keys = { anthropic: "a-key", openai: "", google: "g-key" };
    rememberKeys(keys, true);
    expect(local.getItem(`${KEY_PREFIX}anthropic`)).toBe("a-key");
    expect(local.getItem(`${KEY_PREFIX}google`)).toBe("g-key");
    expect(local.getItem(`${KEY_PREFIX}openai`)).toBeNull();

    rememberKeys(keys, false);
    expect(local.getItem(`${KEY_PREFIX}anthropic`)).toBeNull();
    expect(local.getItem(`${KEY_PREFIX}google`)).toBeNull();
    expect(session.getItem(`${KEY_PREFIX}anthropic`)).toBe("a-key");
  });
});
