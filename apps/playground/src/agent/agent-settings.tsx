import { Glass } from "@/skins/glass";
import * as React from "react";
import {
  ArrowRight01Icon,
  SquareArrowUpRightIcon,
  Tick02Icon,
  ViewIcon,
  ViewOffIcon,
} from "@hugeicons/core-free-icons";
import { HugeiconsIcon } from "@hugeicons/react";
import { Button } from "@/components/ui/button";
import {
  Collapsible,
  CollapsiblePanel,
  CollapsibleTrigger,
} from "@/components/ui/collapsible";
import { Input } from "@/components/ui/input";
import { Switch } from "@/components/ui/switch";
import { cn } from "@/lib/utils";
import {
  HARNESSES,
  PROVIDERS,
  harnessInfo,
  normalizeSettings,
  type AgentKeys,
  type AgentSettings,
} from "./settings";
import type { AgentProviderId } from "./types";

const OPENAI_APIS: ReadonlyArray<{
  id: AgentSettings["openaiApi"];
  label: string;
}> = [
  { id: "auto", label: "Automatic" },
  { id: "responses", label: "Responses" },
  { id: "chat", label: "Chat Completions" },
];

function Section({
  title,
  hint,
  children,
}: {
  title: string;
  hint?: React.ReactNode;
  children: React.ReactNode;
}): React.ReactElement {
  return (
    <section className="flex flex-col gap-2">
      <h3 className="font-medium text-[13px]">{title}</h3>
      {children}
      {hint ? (
        <p className="text-muted-foreground text-xs leading-relaxed">{hint}</p>
      ) : null}
    </section>
  );
}

function SwitchRow({
  label,
  hint,
  checked,
  onCheckedChange,
}: {
  label: string;
  hint: string;
  checked: boolean;
  onCheckedChange(checked: boolean): void;
}): React.ReactElement {
  const id = React.useId();
  return (
    <div className="flex items-start gap-3">
      <label className="min-w-0 flex-1 cursor-pointer" htmlFor={id}>
        <span className="block text-[13px]">{label}</span>
        <span className="block text-muted-foreground text-xs leading-relaxed">
          {hint}
        </span>
      </label>
      <Switch
        checked={checked}
        className="mt-0.5 data-checked:bg-brand"
        id={id}
        onCheckedChange={onCheckedChange}
      />
    </div>
  );
}

export interface AgentSettingsViewProps {
  settings: AgentSettings;
  keys: AgentKeys;
  onSettingsChange(settings: AgentSettings): void;
  onKeyChange(provider: AgentProviderId, key: string): void;
  onDone(): void;
}

/** Where the user picks a harness and a model, and pastes in their own key. */
export function AgentSettingsView({
  settings,
  keys,
  onSettingsChange,
  onKeyChange,
  onDone,
}: AgentSettingsViewProps): React.ReactElement {
  const [showKey, setShowKey] = React.useState(false);
  const harness = harnessInfo(settings.harness);
  const provider = PROVIDERS[settings.provider];
  const model = settings.models[settings.provider];
  const key = keys[settings.provider];
  const baseURL = settings.baseURLs[settings.provider];
  const modelId = React.useId();
  const keyId = React.useId();
  const baseURLId = React.useId();
  const openaiApiId = React.useId();

  const change = (patch: Partial<AgentSettings>): void => {
    onSettingsChange(normalizeSettings({ ...settings, ...patch }));
  };

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className="flex min-h-0 flex-1 flex-col gap-5 overflow-y-auto px-4 py-4 [scrollbar-width:thin]">
        <Section
          hint="Each one runs the same document tools. This is the code an app would write to plug them into the SDK it already uses."
          title="Harness"
        >
          <div aria-label="Harness" className="flex flex-col gap-1.5" role="group">
            {HARNESSES.map((entry) => {
              const selected = entry.id === harness.id;
              return (
                <button
                  aria-pressed={selected}
                  className={cn(
                    "flex items-start gap-2.5 rounded-lg border px-3 py-2 text-left outline-none transition-colors focus-visible:ring-2 focus-visible:ring-ring",
                    selected
                      ? "border-brand/45 bg-brand/6 dark:bg-brand/12"
                      : "hover:bg-accent"
                  )}
                  key={entry.id}
                  onClick={() => change({ harness: entry.id })}
                  type="button"
                >
                  <Glass kind="button" />
                  <span
                    className={cn(
                      "mt-0.5 flex size-4 shrink-0 items-center justify-center rounded-full border",
                      selected &&
                        "border-brand bg-brand text-brand-foreground"
                    )}
                  >
                    {selected ? <HugeiconsIcon icon={Tick02Icon} aria-hidden="true" className="size-3" strokeWidth={3} /> : null}
                  </span>
                  <span className="min-w-0">
                    <span className="flex flex-wrap items-baseline gap-x-2">
                      <span className="font-medium text-[13px]">
                        {entry.label}
                      </span>
                      <code className="font-mono text-[11px] text-muted-foreground">
                        {entry.packageName}
                      </code>
                    </span>
                    <span className="block text-muted-foreground text-xs leading-relaxed">
                      {entry.description}
                    </span>
                  </span>
                </button>
              );
            })}
          </div>
        </Section>

        {harness.providers.length > 1 ? (
          <Section title="Provider">
            <div
              aria-label="Provider"
              className="flex gap-1 rounded-lg bg-muted p-1"
              role="group"
            >
              {harness.providers.map((id) => (
                <button
                  aria-pressed={id === settings.provider}
                  className={cn(
                    "flex-1 rounded-md px-2 py-1 text-[13px] outline-none transition-colors focus-visible:ring-2 focus-visible:ring-ring",
                    id === settings.provider
                      ? "bg-background font-medium shadow-xs"
                      : "text-muted-foreground hover:text-foreground"
                  )}
                  key={id}
                  onClick={() => change({ provider: id })}
                  type="button"
                >
                  <Glass kind="button" />
                  {PROVIDERS[id].label}
                </button>
              ))}
            </div>
          </Section>
        ) : null}

        <Section
          hint={
            provider.models.length > 0
              ? "Pick one, or type any model id the provider accepts."
              : "Type the id of the model to use, exactly as the provider names it."
          }
          title="Model"
        >
          <Input
            aria-label="Model id"
            autoCapitalize="off"
            autoComplete="off"
            autoCorrect="off"
            className="font-mono"
            id={modelId}
            onChange={(event) =>
              change({
                models: {
                  ...settings.models,
                  [settings.provider]: event.target.value,
                },
              })
            }
            placeholder="Model id"
            spellCheck={false}
            value={model}
          />
          {provider.models.length > 0 ? (
            <div className="flex flex-wrap gap-1.5">
              {provider.models.map((entry) => {
                const selected = entry.id === model.trim();
                return (
                  <button
                    aria-pressed={selected}
                    className={cn(
                      "rounded-full border px-2.5 py-0.5 text-xs outline-none transition-colors focus-visible:ring-2 focus-visible:ring-ring",
                      selected
                        ? "border-brand/45 bg-brand/8 text-foreground dark:bg-brand/15"
                        : "text-muted-foreground hover:bg-accent hover:text-foreground"
                    )}
                    key={entry.id}
                    onClick={() =>
                      change({
                        models: {
                          ...settings.models,
                          [settings.provider]: entry.id,
                        },
                      })
                    }
                    title={entry.id}
                    type="button"
                  >
                    <Glass kind="button" />
                    {entry.label}
                  </button>
                );
              })}
            </div>
          ) : null}
        </Section>

        <Section
          hint={
            <>
              Cleared when you refresh or close this page. Sent directly to{" "}
              {baseURL.trim() ? "the address below" : provider.label}. Use a key you can revoke.{" "}
              <a
                className="inline-flex items-center gap-0.5 text-foreground underline underline-offset-3 hover:no-underline"
                href={provider.keysUrl}
                rel="noreferrer noopener"
                target="_blank"
              >
                Get a key
                <HugeiconsIcon icon={SquareArrowUpRightIcon} aria-hidden="true" className="size-3" />
              </a>
            </>
          }
          title={`${provider.label} API key`}
        >
          <div className="flex gap-1.5">
            <Input
              aria-label={`${provider.label} API key`}
              autoCapitalize="off"
              autoComplete="off"
              autoCorrect="off"
              className="font-mono"
              data-1p-ignore
              data-lpignore="true"
              id={keyId}
              onChange={(event) =>
                onKeyChange(settings.provider, event.target.value.trim())
              }
              placeholder={provider.keyPlaceholder}
              spellCheck={false}
              type={showKey ? "text" : "password"}
              value={key}
            />
            <Button
              aria-label={showKey ? "Hide key" : "Show key"}
              aria-pressed={showKey}
              onClick={() => setShowKey(!showKey)}
              size="icon"
              variant="outline"
            >
              {showKey ? <HugeiconsIcon icon={ViewOffIcon} aria-hidden="true" /> : <HugeiconsIcon icon={ViewIcon} aria-hidden="true" />}
            </Button>
          </div>
          {key ? (
            <Button
              className="self-end text-muted-foreground"
              onClick={() => onKeyChange(settings.provider, "")}
              size="xs"
              variant="ghost"
            >
              Clear key
            </Button>
          ) : null}
        </Section>

        <section className="flex flex-col gap-4">
          <h3 className="font-medium text-[13px]">Editing</h3>
          <SwitchRow
            checked={settings.proposeEdits}
            label="Propose edits"
            hint="Review changes before applying them."
            onCheckedChange={(checked) => change({ proposeEdits: checked })}
          />
          <SwitchRow
            checked={settings.streamEdits}
            label="Stream edits"
            hint="Show text in the document as the assistant writes."
            onCheckedChange={(checked) => change({ streamEdits: checked })}
          />
          <SwitchRow
            checked={settings.followEdits}
            label="Follow the assistant"
            hint="Scroll to each change in the document."
            onCheckedChange={(checked) => change({ followEdits: checked })}
          />
          <SwitchRow
            checked={settings.trackChanges}
            label="Track direct edits in Word"
            hint="Save supported edits as Word revisions. Use Propose edits to review other changes."
            onCheckedChange={checked => change({ trackChanges: checked })}
          />
        </section>

        <Collapsible
          defaultOpen={Boolean(baseURL.trim()) || settings.openaiApi !== "auto"}
        >
          <CollapsibleTrigger className="group/advanced flex items-center gap-1 rounded-sm text-[13px] text-muted-foreground outline-none hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring">
            <HugeiconsIcon icon={ArrowRight01Icon} aria-hidden="true" className="size-3.5 transition-transform group-data-panel-open/advanced:rotate-90" />
            Advanced
          </CollapsibleTrigger>
          <CollapsiblePanel>
            <div className="flex flex-col gap-2 pt-3">
              <label className="font-medium text-[13px]" htmlFor={baseURLId}>
                API address
              </label>
              <Input
                aria-label="API address"
                autoCapitalize="off"
                autoComplete="off"
                autoCorrect="off"
                className="font-mono"
                id={baseURLId}
                onChange={(event) =>
                  change({
                    baseURLs: {
                      ...settings.baseURLs,
                      [settings.provider]: event.target.value,
                    },
                  })
                }
                placeholder={`${provider.label}'s own`}
                spellCheck={false}
                type="url"
                value={baseURL}
              />
              <p className="text-muted-foreground text-xs leading-relaxed">
                For a proxy, a gateway or a model running locally. Requests and
                your key go to this address instead of {provider.label}. A
                server that needs no key can be used without one.
              </p>
            </div>
            {settings.provider === "openai" ? (
              <div className="flex flex-col gap-2 pt-4">
                <span className="font-medium text-[13px]" id={openaiApiId}>
                  OpenAI API
                </span>
                <div
                  aria-labelledby={openaiApiId}
                  className="flex gap-1 rounded-lg bg-muted p-1"
                  role="group"
                >
                  {OPENAI_APIS.map((entry) => (
                    <button
                      aria-pressed={entry.id === settings.openaiApi}
                      className={cn(
                        "flex-1 whitespace-nowrap rounded-md px-2 py-1 text-[13px] outline-none transition-colors focus-visible:ring-2 focus-visible:ring-ring",
                        entry.id === settings.openaiApi
                          ? "bg-background font-medium shadow-xs"
                          : "text-muted-foreground hover:text-foreground"
                      )}
                      key={entry.id}
                      onClick={() => change({ openaiApi: entry.id })}
                      type="button"
                    >
                      <Glass kind="button" />
                      {entry.label}
                    </button>
                  ))}
                </div>
                <p className="text-muted-foreground text-xs leading-relaxed">
                  Automatic speaks Responses to OpenAI, which its current
                  models need for tool calls, and Chat Completions to a custom
                  address, which is what most compatible servers understand.
                </p>
              </div>
            ) : null}
          </CollapsiblePanel>
        </Collapsible>
      </div>

      <div className="flex items-center justify-end gap-2 border-t px-4 py-2.5">
        <Button
          className="border-brand bg-brand text-brand-foreground shadow-brand/24 hover:bg-brand/90"
          onClick={onDone}
          size="sm"
        >
          Done
        </Button>
      </div>
    </div>
  );
}
