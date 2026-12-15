import { Glass } from "@/skins/glass";
import { AgentSymbol } from "@/skins/agent-symbol";
import * as React from "react";
import { parseDocxForViewer } from "@extend-ai/react-docx";
import type {
  DocxBlockId,
  DocxDocumentStore,
} from "@extend-ai/react-docx/agent";
import {
  AlertCircleIcon,
  ArrowLeft02Icon,
  ArrowRight01Icon,
  ArrowUp02Icon,
  Attachment02Icon,
  BrainIcon,
  Cancel01Icon,
  Edit02Icon,
  File01Icon,
  ImageAdd01Icon,
  Image01Icon,
  MinusSignIcon,
  PencilEdit02Icon,
  PencilIcon,
  PlusSignIcon,
  Search01Icon,
  SlidersHorizontalIcon,
  StopIcon,
  Target01Icon,
  TextSelectionIcon,
  UndoIcon,
  Wrench01Icon,
} from "@hugeicons/core-free-icons";
import { HugeiconsIcon } from "@hugeicons/react";
import { Bubble, BubbleContent } from "@/components/ui/bubble";
import { Button } from "@/components/ui/button";
import {
  Collapsible,
  CollapsiblePanel,
  CollapsibleTrigger,
} from "@/components/ui/collapsible";
import {
  InputGroup,
  InputGroupAddon,
  InputGroupTextarea,
} from "@/components/ui/input-group";
import { Marker, MarkerContent, MarkerIcon } from "@/components/ui/marker";
import { Message, MessageContent } from "@/components/ui/message";
import {
  MessageScroller,
  MessageScrollerButton,
  MessageScrollerContent,
  MessageScrollerItem,
  MessageScrollerProvider,
  MessageScrollerViewport,
} from "@/components/ui/message-scroller";
import {
  Tooltip,
  TooltipPopup,
  TooltipTrigger,
} from "@/components/ui/tooltip";
import { cn } from "@/lib/utils";
import { AgentSettingsView } from "./agent-settings";
import { attachmentStatus } from "./chat";
import type {
  AgentChat,
  AgentChatState,
  ChatAssistantMessage,
  ChatChange,
  ChatMessage,
  ChatReasoningPart,
  ChatToolPart,
  ChatUserMessage,
} from "./chat";
import clippyImage from "./clippy.webp";
import "./clippy-motion.css";
import { ClippySprite, ClippyToolIcon, type ClippyAnimation } from "./clippy-tool-icon";
import { createEditFollower } from "./follow";
import type { LiveEditWriting } from "@extend-ai/react-docx/agent";
import { ProposalCard } from "./proposal-card";
import { Markdown } from "./markdown";
import {
  PROVIDERS,
  harnessInfo,
  loadSettings,
  modelConfig,
  modelLabel,
  saveSettings,
  type AgentKeys,
  type AgentSettings,
} from "./settings";
import type { AgentProviderId } from "./types";
import { agentChatFor, useAgentChatState } from "./use-agent-chat";

const SUGGESTIONS = [
  "Summarize this document in a few sentences",
  "Fix spelling and grammar",
  "Make the first section shorter and clearer",
  "Add a short conclusion at the end",
];

const BRAND_BUTTON =
  "border-brand bg-brand text-brand-foreground shadow-brand/24 hover:bg-brand/90 data-pressed:bg-brand/90";

/** Lights up a block in the document for a moment, without moving anything. */
function flashBlock(root: HTMLElement | null, block: DocxBlockId): void {
  if (!root) {
    return;
  }
  const escaped =
    typeof CSS !== "undefined" && "escape" in CSS ? CSS.escape(block) : block;
  for (const element of root.querySelectorAll<HTMLElement>(
    `[data-docx-source-id="${escaped}"]`
  )) {
    element.animate(
      [
        { backgroundColor: "color-mix(in srgb, var(--brand) 24%, transparent)" },
        { backgroundColor: "color-mix(in srgb, var(--brand) 24%, transparent)", offset: 0.35 },
        { backgroundColor: "transparent" },
      ],
      { duration: 1600, easing: "ease-out" }
    );
  }
}

function formatTokens(count: number): string {
  return count >= 10_000
    ? `${Math.round(count / 1000)}k`
    : count >= 1000
      ? `${(count / 1000).toFixed(1)}k`
      : String(count);
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function plural(count: number, one: string, many = `${one}s`): string {
  return `${count} ${count === 1 ? one : many}`;
}

// --- Rows of the transcript ---

const UserRow = React.memo(function UserRow({
  message,
}: {
  message: ChatUserMessage;
}): React.ReactElement {
  return (
    <Message align="end">
      <MessageContent>
        <Bubble align="end" className="max-w-[88%]" variant="tinted">
          {message.referenceName && (
            <div className="flex min-w-0 items-center gap-1 text-xs">
              <HugeiconsIcon icon={Attachment02Icon} aria-hidden="true" className="size-3.5 shrink-0" />
              <span className="truncate">{message.referenceName}</span>
            </div>
          )}
          {message.imageNames?.map((name, index) => (
            <div key={index} className="flex min-w-0 items-center gap-1 text-xs">
              <HugeiconsIcon icon={Image01Icon} aria-hidden="true" className="size-3.5 shrink-0" />
              <span className="truncate">{name}</span>
            </div>
          ))}
          <BubbleContent className="whitespace-pre-wrap text-[13px]">
            {message.text}
          </BubbleContent>
        </Bubble>
      </MessageContent>
    </Message>
  );
});

const TOOL_ANIMATIONS = new Map<string, ClippyAnimation>([
  ["docx_read", "CheckingSomething"],
  ["docx_find", "Searching"],
  ["docx_edit", "Writing"],
  ["docx_insert_at_page", "Writing"],
]);

function ReasoningRow({
  part,
}: {
  part: ChatReasoningPart;
}): React.ReactElement {
  return (
    <Collapsible>
      <CollapsibleTrigger className="group/row flex max-w-full items-center gap-2 rounded-sm text-[13px] text-muted-foreground outline-none hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring">
        {part.done ? (
          <MarkerIcon className="flex h-5 w-7 items-center justify-center">
            <HugeiconsIcon icon={BrainIcon} aria-hidden="true" />
          </MarkerIcon>
        ) : (
          <ClippySprite animation="Thinking" />
        )}
        <span className={cn("truncate", !part.done && "shimmer")}>
          {part.done ? "Thought about it" : "Thinking…"}
        </span>
        <HugeiconsIcon icon={ArrowRight01Icon} aria-hidden="true" className="size-3.5 shrink-0 opacity-70 transition-transform group-data-panel-open/row:rotate-90" />
      </CollapsibleTrigger>
      <CollapsiblePanel>
        <div className="mt-1.5 ms-2 whitespace-pre-wrap border-s-2 ps-3.5 text-muted-foreground text-xs leading-relaxed">
          {part.text}
        </div>
      </CollapsiblePanel>
    </Collapsible>
  );
}

interface ToolSummary {
  icon: React.ReactNode;
  label: string;
  /** Still under way: shown with a shimmer. */
  active: boolean;
  tone: "normal" | "muted" | "error";
}

function summarizeTool(part: ChatToolPart, writing: boolean): ToolSummary {
  const input = isRecord(part.input) ? part.input : {};
  const structured = part.result?.structuredContent;
  const active = part.state === "input" || part.state === "running";
  const tone =
    part.state === "failed"
      ? "error"
      : part.state === "abandoned"
        ? "muted"
        : "normal";

  switch (part.name) {
    case "docx_read":
      return {
        icon: <HugeiconsIcon icon={File01Icon} aria-hidden="true" />,
        label: active
          ? "Reading the document…"
          : part.state === "failed"
            ? "Could not read the document"
            : part.state === "abandoned"
              ? "Did not read the document"
              : input.reference === true ? "Read the reference document"
              : input.comments === true ? "Read reviewer comments"
              : typeof input.page === "number" ? `Read page ${input.page}`
              : input.outline === true
                ? "Read the outline"
                : typeof input.from === "string"
                  ? "Read further into the document"
                  : "Read the document",
        active,
        tone,
      };
    case "docx_find": {
      const query =
        typeof input.query === "string" && input.query
          ? ` for “${input.query}”`
          : "";
      const total =
        isRecord(structured) && typeof structured.total === "number"
          ? structured.total
          : undefined;
      return {
        icon: <HugeiconsIcon icon={Search01Icon} aria-hidden="true" />,
        label: active
          ? `Searching${query}…`
          : part.state === "failed"
            ? `Could not search${query}`
            : part.state === "abandoned"
              ? "Did not search"
              : `Searched${query}${
                  total === undefined
                    ? ""
                    : ` · ${total === 0 ? "nothing found" : plural(total, "match", "matches")}`
                }`,
        active,
        tone,
      };
    }
    case "docx_insert_at_page":
    case "docx_edit": {
      if (part.state === "input") {
        return {
          icon: <HugeiconsIcon icon={PencilEdit02Icon} aria-hidden="true" />,
          label: writing ? "Writing in the document…" : "Preparing an edit…",
          active,
          tone,
        };
      }
      if (part.state === "running") {
        return { icon: <HugeiconsIcon icon={PencilEdit02Icon} aria-hidden="true" />, label: "Editing…", active, tone };
      }
      if (part.state === "abandoned") {
        // Whatever the reason: the turn was stopped, the reply was cut off,
        // or what the model wrote could not be read as an edit. The turn's
        // own status, or what the model says next, tells which.
        return {
          icon: <HugeiconsIcon icon={PencilEdit02Icon} aria-hidden="true" />,
          label: "The edit was not made",
          active,
          tone,
        };
      }
      const touched =
        isRecord(structured) && Array.isArray(structured.touched)
          ? structured.touched.length
          : 0;
      const refused =
        isRecord(structured) && Array.isArray(structured.refused)
          ? structured.refused.length
          : 0;
      const label =
        touched > 0
          ? `${structured?.proposed ? "Proposed edits to" : "Edited"} ${plural(touched, "block")}${
              refused > 0 ? ` · ${refused} refused` : ""
            }`
          : refused > 0
            ? `${plural(refused, "edit")} refused`
            : part.state === "failed"
              ? "The edit could not be made"
              : "Nothing to change";
      return {
        icon: <HugeiconsIcon icon={PencilEdit02Icon} aria-hidden="true" />,
        label,
        active,
        tone: touched > 0 ? "normal" : tone,
      };
    }
    default:
      return {
        icon: <HugeiconsIcon icon={Wrench01Icon} aria-hidden="true" />,
        label: active ? `Running ${part.name}…` : part.name,
        active,
        tone,
      };
  }
}

function prettyJson(value: unknown): string {
  try {
    return JSON.stringify(value, null, 2) ?? "";
  } catch {
    return String(value);
  }
}

function ToolRow({
  part,
  writing,
  latest,
  onReveal,
}: {
  part: ChatToolPart;
  writing: LiveEditWriting | undefined;
  latest: boolean;
  onReveal(block: DocxBlockId): void;
}): React.ReactElement {
  const summary = summarizeTool(part, writing !== undefined);
  const animation = TOOL_ANIMATIONS.get(part.name);
  const writingBlock = writing?.blocks[writing.blocks.length - 1];
  const inputText =
    part.input !== undefined ? prettyJson(part.input) : part.inputText;
  const resultText = part.result?.content.map((entry) => entry.text).join("\n");

  return (
    <Collapsible>
      <Marker
        className={cn(
          "text-[13px]",
          summary.tone === "error" && "text-destructive-foreground"
        )}
      >
        <CollapsibleTrigger className="group/row flex min-w-0 items-center gap-2 rounded-sm text-left outline-none hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring">
          {animation ? (
            <ClippyToolIcon
              animation={animation}
              active={summary.active}
              justFinished={latest && part.state === "done"}
              icon={summary.icon}
            />
          ) : summary.active ? (
            <ClippySprite animation="Processing" />
          ) : (
            <MarkerIcon className="flex h-5 w-7 items-center justify-center">{summary.icon}</MarkerIcon>
          )}
          <MarkerContent className={cn("truncate", summary.active && "shimmer")}>
            {summary.label}
          </MarkerContent>
          <HugeiconsIcon icon={ArrowRight01Icon} aria-hidden="true" className="size-3.5! shrink-0 opacity-70 transition-transform group-data-panel-open/row:rotate-90" />
        </CollapsibleTrigger>
        {writingBlock ? (
          <Button
            className="ms-auto h-6 shrink-0 px-1.5 text-xs sm:h-6"
            onClick={() => onReveal(writingBlock)}
            size="xs"
            variant="ghost"
          >
            <HugeiconsIcon icon={Target01Icon} aria-hidden="true" />
            Show
          </Button>
        ) : null}
      </Marker>
      <CollapsiblePanel>
        <div className="mt-2 ms-2 flex flex-col gap-2 border-s-2 ps-3.5">
          <ToolDetail label={`${part.name} input`} text={inputText} />
          {resultText ? <ToolDetail label="Result" text={resultText} /> : null}
        </div>
      </CollapsiblePanel>
    </Collapsible>
  );
}

function ToolDetail({
  label,
  text,
}: {
  label: string;
  text: string;
}): React.ReactElement {
  return (
    <div className="min-w-0">
      <div className="mb-1 font-medium text-[11px] text-muted-foreground">
        {label}
      </div>
      <pre className="max-h-48 overflow-auto whitespace-pre-wrap rounded-md border bg-muted/60 px-2 py-1.5 font-mono text-[11px] leading-relaxed wrap-anywhere [scrollbar-width:thin]">
        {text || "…"}
      </pre>
    </div>
  );
}

const CHANGE_LABELS: Record<ChatChange["change"], string> = {
  changed: "Changed",
  created: "Added",
  removed: "Removed",
};

function ChangeGlyph({
  change,
}: {
  change: ChatChange["change"];
}): React.ReactElement {
  const icon = change === "created" ? PlusSignIcon : change === "removed" ? MinusSignIcon : PencilIcon;
  return (
    <span
      className={cn(
        "flex size-4 shrink-0 items-center justify-center rounded-sm",
        change === "created" && "bg-success/12 text-success-foreground",
        change === "removed" && "bg-destructive/10 text-destructive-foreground",
        change === "changed" && "bg-brand/10 text-brand"
      )}
      title={CHANGE_LABELS[change]}
    >
      <HugeiconsIcon icon={icon} aria-hidden="true" className="size-3" strokeWidth={2.5} />
    </span>
  );
}

const SHOWN_CHANGES = 5;

function ChangesCard({
  message,
  onReveal,
  onRevert,
}: {
  message: ChatAssistantMessage;
  onReveal(block: DocxBlockId): void;
  onRevert(messageId: string): void;
}): React.ReactElement | null {
  const [expanded, setExpanded] = React.useState(false);
  const { changes } = message;
  if (changes.length === 0) {
    return null;
  }
  const inert = message.reverted || message.detached;
  const shown = expanded ? changes : changes.slice(0, SHOWN_CHANGES);
  return (
    <div data-slot="changes-card" className="overflow-hidden rounded-lg border bg-background shadow-xs/5">
      <div className="flex h-8 items-center gap-2 border-b bg-muted/40 ps-2.5 pe-1">
        <span className="font-medium text-xs">
          {message.reverted
            ? "Changes undone"
            : `${plural(changes.length, "change")} in the document`}
        </span>
        {inert || message.status === "working" ? null : (
          <Button
            className="ms-auto h-6 px-1.5 text-xs sm:h-6"
            onClick={() => onRevert(message.id)}
            size="xs"
            variant="ghost"
          >
            <HugeiconsIcon icon={UndoIcon} aria-hidden="true" />
            Undo
          </Button>
        )}
      </div>
      <ul className="py-1">
        {shown.map((change) => {
          const gone = change.change === "removed" || inert;
          return (
            <li key={change.block}>
              <button
                className={cn(
                  "flex w-full items-center gap-2 px-2.5 py-1 text-left text-xs outline-none",
                  gone
                    ? "cursor-default"
                    : "hover:bg-accent focus-visible:bg-accent"
                )}
                disabled={gone}
                onClick={() => onReveal(change.block)}
                title={gone ? undefined : "Show in the document"}
                type="button"
              >
                <Glass kind="button" />
                <ChangeGlyph change={change.change} />
                <span
                  className={cn(
                    "min-w-0 flex-1 truncate",
                    (change.change === "removed" || message.reverted) &&
                      "text-muted-foreground line-through",
                    !change.preview && "text-muted-foreground italic"
                  )}
                >
                  {change.preview || "Empty paragraph"}
                </span>
              </button>
            </li>
          );
        })}
      </ul>
      {changes.length > SHOWN_CHANGES ? (
        <button
          className="w-full border-t px-2.5 py-1 text-left text-muted-foreground text-xs outline-none hover:bg-accent hover:text-foreground focus-visible:bg-accent"
          aria-expanded={expanded}
          onClick={() => setExpanded(!expanded)}
          type="button"
        >
          <Glass kind="button" />
          {expanded
            ? "Show fewer"
            : `Show all ${changes.length}`}
        </button>
      ) : null}
    </div>
  );
}

const STOP_NOTES: Partial<
  Record<NonNullable<ChatAssistantMessage["stopReason"]>, string>
> = {
  "max-steps":
    "Stopped at the step limit for one turn. Ask it to carry on if there is more to do.",
  length: "The reply was cut off at the model's output limit.",
  refused: "The model declined this request.",
};

const ERROR_TITLES: Record<
  NonNullable<ChatAssistantMessage["error"]>["kind"],
  string
> = {
  auth: "The key was not accepted",
  "rate-limit": "Rate limit reached",
  "bad-request": "The provider rejected the request",
  network: "Could not reach the provider",
  provider: "The provider had a problem",
  other: "Something went wrong",
};

const AssistantRow = React.memo(function AssistantRow({
  message,
  writing,
  onReveal,
  onRevert,
  readOnly,
  onOpenSettings,
}: {
  message: ChatAssistantMessage;
  writing: readonly LiveEditWriting[];
  onReveal(block: DocxBlockId): void;
  onRevert(messageId: string): void;
  readOnly: boolean;
  onOpenSettings(): void;
}): React.ReactElement {
  const working = message.status === "working";
  const last = message.parts[message.parts.length - 1];
  // Between two calls to the model nothing is streaming, and the row should
  // still show that something is going on.
  const waiting =
    working &&
    (!last ||
      (last.type === "tool" &&
        (last.state === "done" || last.state === "failed")));
  const stopNote = message.stopReason
    ? STOP_NOTES[message.stopReason]
    : undefined;
  const settingsHelp =
    message.error?.kind === "auth" || message.error?.kind === "bad-request";

  return (
    <Message>
      <MessageContent className="gap-3">
        {message.parts.map((part, index) =>
          part.type === "text" ? (
            <Bubble className="max-w-full" key={index} variant="ghost">
              <BubbleContent className="w-full">
                <Markdown className="text-[13px]" text={part.text} streaming={working && part === last} />
              </BubbleContent>
            </Bubble>
          ) : part.type === "reasoning" ? (
            <ReasoningRow key={index} part={part} />
          ) : (
            <ToolRow
              key={part.id}
              latest={working && part === last}
              onReveal={onReveal}
              part={part}
              writing={writing.find((entry) => entry.toolCallId === part.id)}
            />
          )
        )}

        {waiting ? (
          <Marker className="text-[13px]">
            <ClippySprite animation={last ? "Processing" : "Thinking"} />
            <MarkerContent className="shimmer">
              {last ? "Working…" : "Thinking…"}
            </MarkerContent>
          </Marker>
        ) : null}

        {!message.detached && !message.reverted && message.status === "done" && message.conflicts?.map(conflict =>
          conflict.decision ? (
            <p key={conflict.block} className="text-xs text-muted-foreground" role="status">{conflict.decision}</p>
          ) : (
            <section key={conflict.block} aria-label="Overlapping edit" className="space-y-2 rounded-lg border p-3 text-xs">
              <button type="button" onClick={() => onReveal(conflict.block)} className="font-medium hover:underline">
                {conflict.insertions.length === 1 ? "Earlier insertion" : "Earlier insertions"}
              </button>
              {conflict.insertions.map(item => (
                <p key={item.id} className="whitespace-pre-wrap wrap-anywhere text-muted-foreground">
                  {item.author && <strong className="font-medium">{item.author} </strong>}“{item.text}”
                </p>
              ))}
              <p className="font-medium">After this edit</p>
              <p className="whitespace-pre-wrap wrap-anywhere">{conflict.replacement.after || "Remove the text"}</p>
              <div className="flex flex-wrap gap-1">
                <Button size="xs" disabled={readOnly} onClick={() => conflict.decide(true)}>
                  {conflict.propose ? "Accept and propose edit" : "Accept and apply edit"}
                </Button>
                <Button size="xs" variant="ghost" onClick={() => conflict.decide(false)}>Keep original</Button>
              </div>
            </section>
          )
        )}
        {message.proposal && !message.detached && <ProposalCard proposal={message.proposal} readOnly={readOnly} />}
        {message.proposalDecision && <p className="text-xs text-muted-foreground" role="status">{message.proposalDecision}</p>}
        <ChangesCard message={message} onReveal={onReveal} onRevert={onRevert} />

        {message.status === "failed" && message.error ? (
          <div
            className="flex flex-col gap-1.5 rounded-lg border border-destructive/24 bg-destructive/6 px-3 py-2.5 text-[13px]"
            role="alert"
          >
            <div className="flex items-center gap-2 font-medium text-destructive-foreground">
              <HugeiconsIcon icon={AlertCircleIcon} aria-hidden="true" className="size-4 shrink-0" />
              {ERROR_TITLES[message.error.kind]}
            </div>
            <p className="wrap-anywhere text-foreground/80 text-xs leading-relaxed">
              {message.error.message}
            </p>
            {settingsHelp ? (
              <Button
                className="mt-0.5 self-start"
                onClick={onOpenSettings}
                size="xs"
                variant="outline"
              >
                <HugeiconsIcon icon={SlidersHorizontalIcon} aria-hidden="true" />
                Open settings
              </Button>
            ) : null}
          </div>
        ) : null}

        {message.status === "stopped" ? (
          <Marker className="text-xs">
            <MarkerIcon>
              <HugeiconsIcon icon={StopIcon} aria-hidden="true" className="size-3!" />
            </MarkerIcon>
            <MarkerContent>Stopped</MarkerContent>
          </Marker>
        ) : null}

        {stopNote ? (
          <Marker className="items-start text-xs">
            <MarkerIcon>
              <HugeiconsIcon icon={AlertCircleIcon} aria-hidden="true" className="size-3.5!" />
            </MarkerIcon>
            <MarkerContent>{stopNote}</MarkerContent>
          </Marker>
        ) : null}

        {!working && message.usage ? (
          <div className="text-[11px] text-muted-foreground/80 tabular-nums">
            {message.model} · {formatTokens(message.usage.inputTokens)} in ·{" "}
            {formatTokens(message.usage.outputTokens)} out
          </div>
        ) : null}
      </MessageContent>
    </Message>
  );
});

function Transcript({
  messages,
  running,
  writing,
  onReveal,
  onRevert,
  readOnly,
  onOpenSettings,
}: {
  messages: readonly ChatMessage[];
  running: boolean;
  writing: readonly LiveEditWriting[];
  onReveal(block: DocxBlockId): void;
  onRevert(messageId: string): void;
  readOnly: boolean;
  onOpenSettings(): void;
}): React.ReactElement {
  const lastId = messages[messages.length - 1]?.id;
  return (
    <MessageScrollerProvider autoScroll={running}>
      <MessageScroller>
        <MessageScrollerViewport>
          <MessageScrollerContent aria-busy={running} className="gap-5 px-4 py-4">
            {messages.map((message) => (
              <MessageScrollerItem
                key={message.id}
                messageId={message.id}
                scrollAnchor={message.role === "user"}
              >
                {message.role === "user" ? (
                  <UserRow message={message} />
                ) : message.role === "note" ? (
                  <Marker className="text-xs" variant="separator">
                    {/* A note can run to two lines: it wraps between the rules
                        instead of pushing them off the panel. */}
                    <MarkerContent className="max-w-[80%] shrink! text-balance">
                      {message.text}
                    </MarkerContent>
                  </Marker>
                ) : (
                  <AssistantRow
                    message={message}
                    onOpenSettings={onOpenSettings}
                    onReveal={onReveal}
                    onRevert={onRevert}
                    readOnly={readOnly}
                    // Only the turn under way has anything being written.
                    writing={message.id === lastId ? writing : NO_WRITING}
                  />
                )}
              </MessageScrollerItem>
            ))}
          </MessageScrollerContent>
        </MessageScrollerViewport>
        <MessageScrollerButton />
      </MessageScroller>
    </MessageScrollerProvider>
  );
}

const NO_WRITING: readonly LiveEditWriting[] = [];

function EmptyState({
  ready,
  providerLabel,
  onSuggest,
  onOpenSettings,
}: {
  ready: boolean;
  providerLabel: string;
  onSuggest(prompt: string): void;
  onOpenSettings(): void;
}): React.ReactElement {
  return (
    <div className="flex min-h-0 flex-1 flex-col items-center justify-center gap-5 overflow-y-auto px-6 py-8 text-center">
      <ClippySprite animation="IdleEyeBrowRaise" large />
      <div className="flex max-w-72 flex-col gap-1.5">
        <p className="text-balance font-semibold text-[15px]">
          Work on this document with an assistant
        </p>
        <p className="text-pretty text-[13px] text-muted-foreground leading-relaxed">
          It reads the document and edits it in place. Each turn is one step
          you can undo.
        </p>
      </div>
      {ready ? (
        <div className="flex w-full max-w-80 flex-col gap-1.5">
          {SUGGESTIONS.map((suggestion) => (
            <button
              className="rounded-lg border bg-background px-3 py-2 text-left text-[13px] shadow-xs/5 outline-none transition-colors hover:bg-accent focus-visible:ring-2 focus-visible:ring-ring"
              key={suggestion}
              onClick={() => onSuggest(suggestion)}
              type="button"
            >
              <Glass kind="button" />
              {suggestion}
            </button>
          ))}
        </div>
      ) : (
        <div className="flex w-full max-w-80 flex-col items-center gap-3 rounded-xl border bg-background px-4 py-4 shadow-xs/5">
          <p className="text-pretty text-[13px] text-muted-foreground leading-relaxed">
            Pick a harness and a model, then enter your{" "}
            {providerLabel} API key for this page session.
          </p>
          <Button className={BRAND_BUTTON} onClick={onOpenSettings} size="sm">
            Set up a model
          </Button>
        </div>
      )}
    </div>
  );
}

/** What the user has selected in the document, kept up to date while shown. */
function useDocumentSelection(chat: AgentChat): string | undefined {
  const [selection, setSelection] = React.useState<string>();
  React.useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const read = (): void => {
      timer = undefined;
      setSelection(chat.getSelection());
    };
    // A selection changes many times while it is being dragged out.
    const readSoon = (): void => {
      timer ??= setTimeout(read, 150);
    };
    read();
    document.addEventListener("selectionchange", readSoon);
    return () => {
      document.removeEventListener("selectionchange", readSoon);
      if (timer !== undefined) {
        clearTimeout(timer);
      }
    };
  }, [chat]);
  return selection;
}

function Composer({
  chat,
  reference,
  images,
  attachments,
  running,
  ready,
  readOnly,
  proposeEdits,
  onProposeEditsChange,
  modelName,
  onSend,
  onStop,
  onOpenSettings,
}: {
  chat: AgentChat;
  reference: AgentChatState["reference"];
  images: AgentChatState["images"];
  attachments: ReturnType<typeof attachmentStatus>;
  running: boolean;
  ready: boolean;
  readOnly: boolean;
  proposeEdits: boolean;
  onProposeEditsChange(value: boolean): void;
  modelName: string;
  onSend(prompt: string): boolean;
  onStop(): void;
  onOpenSettings(): void;
}): React.ReactElement {
  const [draft, setDraft] = React.useState("");
  const inputRef = React.useRef<HTMLTextAreaElement>(null);
  const fileRef = React.useRef<HTMLInputElement>(null);
  const imageRef = React.useRef<HTMLInputElement>(null);
  const { notice, waiting } = attachments;
  const selection = useDocumentSelection(chat);

  React.useEffect(() => {
    inputRef.current?.focus({ preventScroll: true });
  }, []);

  const submit = (): void => {
    if (running || waiting || !draft.trim()) {
      return;
    }
    if (onSend(draft)) {
      setDraft("");
    }
  };

  return (
    <form
      className="flex shrink-0 flex-col gap-1.5 px-3 pt-1 pb-3"
      onSubmit={(event) => {
        event.preventDefault();
        submit();
      }}
    >
      {readOnly ? (
        <p className="px-1 text-[11px] text-muted-foreground">
          Read only is on: the assistant can read the document but not change
          it.
        </p>
      ) : null}
      <InputGroup className="rounded-xl **:[textarea]:min-h-10 **:[textarea]:max-sm:min-h-10">
        {reference && (
          <InputGroupAddon align="block-start" className="min-w-0 gap-1.5">
            <HugeiconsIcon icon={File01Icon} aria-hidden="true" className="size-4 shrink-0" />
            <span className="min-w-0 truncate text-xs" title={reference.name} role="status">
              {reference.status === "loading" ? "Reading…" : reference.status === "failed"
                ? "Could not read document" : reference.name}
            </span>
            <Button type="button" size="icon-xs" variant="ghost" aria-label="Remove reference"
              onClick={() => void chat.attachReference()}>
              <HugeiconsIcon icon={Cancel01Icon} aria-hidden="true" />
            </Button>
          </InputGroupAddon>
        )}
        {images?.length ? (
          <InputGroupAddon align="block-start" className="min-w-0 flex-col items-stretch gap-1">
            <ul className="max-h-28 overflow-y-auto overscroll-contain text-xs">
              {images.map(({ id, name, status, error }, index) => (
                <li key={id} className="flex items-center gap-1.5">
                  <HugeiconsIcon icon={Image01Icon} aria-hidden="true" className="size-4 shrink-0" />
                  <span className="min-w-0 flex-1 truncate" title={name} role="status">
                    {images.length > 1 && `${index + 1}. `}{status === "loading" ? "Reading…" : name}
                    {error && <span className="block whitespace-normal text-destructive-foreground" role="alert">{error}</span>}
                  </span>
                  <Button type="button" size="icon-xs" variant="ghost" aria-label={`Remove image ${name}`}
                    onClick={() => chat.removeImage(id)}>
                    <HugeiconsIcon icon={Cancel01Icon} aria-hidden="true" />
                  </Button>
                </li>
              ))}
            </ul>
            {notice && <span role="status" className="text-xs text-muted-foreground">{notice}</span>}
          </InputGroupAddon>
        ) : null}
        <InputGroupTextarea
          aria-label="Message the assistant"
          className="max-h-44 overflow-y-auto text-[13px] leading-relaxed [scrollbar-width:thin]"
          onChange={(event) => setDraft(event.target.value)}
          onPaste={(event) => {
            if (readOnly || event.clipboardData.getData("text/plain")) return;
            const files = [...event.clipboardData.files].filter(file => file.type.startsWith("image/"));
            if (files.length) {
              event.preventDefault();
              void chat.attachImages(files);
            }
          }}
          onKeyDown={(event) => {
            if (
              event.key === "Enter" &&
              !event.shiftKey &&
              !event.nativeEvent.isComposing
            ) {
              event.preventDefault();
              submit();
            }
          }}
          placeholder={
            readOnly
              ? "Ask about this document…"
              : "Ask for an edit, or ask about this document…"
          }
          ref={inputRef}
          rows={1}
          value={draft}
        />
        <InputGroupAddon align="block-end" className="gap-1.5 pt-0.5">
          <input
            type="file"
            hidden
            accept=".docx"
            aria-label="Attach reference document"
            ref={fileRef}
            onChange={event => {
              const file = event.currentTarget.files?.[0];
              event.currentTarget.value = "";
              if (!file) return;
              void chat.attachReference({
                name: file.name,
                async load(signal) {
                  const parsed = await parseDocxForViewer(file, { signal, loadEmbeddedFonts: false });
                  parsed.dispose();
                  return parsed.model;
                },
              });
              inputRef.current?.focus({ preventScroll: true });
            }}
          />
          <Button type="button" size="icon-xs" variant="ghost" aria-label="Attach reference"
            title="Attach a read-only Word document for this message"
            onClick={() => fileRef.current?.click()}>
            <HugeiconsIcon icon={Attachment02Icon} aria-hidden="true" className="size-4!" />
          </Button>
          {!readOnly && (
            <>
              <input
                type="file"
                hidden
                multiple
                accept="image/png,image/jpeg,image/gif,image/bmp"
                aria-label="Attach images to insert"
                ref={imageRef}
                onChange={event => {
                  const files = [...(event.currentTarget.files ?? [])];
                  event.currentTarget.value = "";
                  if (files.length) void chat.attachImages(files);
                  inputRef.current?.focus({ preventScroll: true });
                }}
              />
              <Button type="button" size="icon-xs" variant="ghost" aria-label="Attach images"
                title="Insert local images. The assistant receives only image IDs."
                onClick={() => imageRef.current?.click()}>
                <HugeiconsIcon icon={ImageAdd01Icon} aria-hidden="true" className="size-4!" />
              </Button>
            </>
          )}
          <button
            className={cn(
              "flex h-6 min-w-0 max-w-[46%] items-center gap-1 rounded-md px-1.5 text-xs outline-none transition-colors hover:bg-accent focus-visible:ring-2 focus-visible:ring-ring",
              ready ? "text-muted-foreground hover:text-foreground" : "text-brand"
            )}
            onClick={onOpenSettings}
            title="Harness, model and key"
            type="button"
          >
            <Glass kind="button" />
            <HugeiconsIcon icon={SlidersHorizontalIcon} aria-hidden="true" className="size-3.5! shrink-0" />
            <span className="truncate">{ready ? modelName : "Set up a model"}</span>
          </button>
          {!readOnly && (
            <button
              aria-label="Propose edits"
              aria-pressed={proposeEdits}
              className={cn("flex h-6 shrink-0 items-center gap-1 rounded-md px-1.5 text-xs outline-none hover:bg-accent focus-visible:ring-2 focus-visible:ring-ring",
                proposeEdits ? "bg-brand/10 text-brand" : "text-muted-foreground")}
              onClick={() => onProposeEditsChange(!proposeEdits)}
              title="Review suggested changes before applying them"
              type="button"
            >
              <Glass kind="button" />
              <HugeiconsIcon icon={PencilEdit02Icon} aria-hidden="true" className="size-3.5!" />
              Propose edits
            </button>
          )}
          {selection ? (
            <span
              className="flex h-6 min-w-0 items-center gap-1 rounded-md bg-brand/8 px-1.5 text-foreground/80 text-xs dark:bg-brand/16"
              title={`The assistant is told what you have selected:\n${selection}`}
            >
              <HugeiconsIcon icon={TextSelectionIcon} aria-hidden="true" className="size-3.5! shrink-0 text-brand" />
              <span className="truncate">Selection</span>
            </span>
          ) : null}
          <div className="ms-auto flex shrink-0">
            {running ? (
              <Button
                aria-label="Stop"
                className="rounded-full"
                onClick={onStop}
                size="icon-sm"
                variant="outline"
              >
                <HugeiconsIcon icon={StopIcon} aria-hidden="true" className="size-3! fill-current" />
              </Button>
            ) : (
              <Button
                aria-label="Send"
                className={cn("rounded-full", BRAND_BUTTON)}
                disabled={waiting || !draft.trim()}
                size="icon-sm"
                type="submit"
              >
                <HugeiconsIcon icon={ArrowUp02Icon} aria-hidden="true" />
              </Button>
            )}
          </div>
        </InputGroupAddon>
      </InputGroup>
    </form>
  );
}

function HeaderButton({
  label,
  children,
  ...props
}: React.ComponentProps<typeof Button> & {
  label: string;
}): React.ReactElement {
  return (
    <Tooltip>
      <TooltipTrigger
        render={
          <Button aria-label={label} size="icon-sm" variant="ghost" {...props} />
        }
      >
        {children}
      </TooltipTrigger>
      <TooltipPopup side="bottom">{label}</TooltipPopup>
    </Tooltip>
  );
}

export interface AgentPanelProps {
  onStartTrackedStream(): () => void;
  keys: AgentKeys;
  onKeyChange(provider: AgentProviderId, key: string): void;
  /** The editor's document, as the assistant's tools reach it. */
  store: DocxDocumentStore;
  /** The element the document is drawn in, for pointing at blocks. */
  viewerRootRef: React.RefObject<HTMLElement | null>;
  /** The assistant may read the document but not change it. */
  readOnly: boolean;
  onClose(): void;
}

/**
 * The assistant: a chat beside the document, run by whichever harness and
 * model the user picks, with their own key.
 */
export const AgentPanel = React.memo(function AgentPanel({
  keys,
  onKeyChange,
  store,
  viewerRootRef,
  onStartTrackedStream,
  readOnly,
  onClose,
}: AgentPanelProps): React.ReactElement {
  const chat = agentChatFor(store);
  const state = useAgentChatState(chat);
  const [settings, setSettings] = React.useState<AgentSettings>(loadSettings);
  const [view, setView] = React.useState<"chat" | "settings">("chat");

  const config = React.useMemo(
    () => modelConfig(settings, keys),
    [settings, keys]
  );
  const ready = Boolean(config.model && (config.apiKey || config.baseURL));
  const provider = PROVIDERS[settings.provider];
  const modelName = modelLabel(settings.provider, config.model);

  const changeSettings = (next: AgentSettings): void => {
    setSettings(next);
    saveSettings(next);
  };

  const openSettings = React.useCallback(() => setView("settings"), []);
  const reveal = React.useCallback(
    (block: DocxBlockId) => {
      chat.reveal(block);
      flashBlock(viewerRootRef.current, block);
    },
    [chat, viewerRootRef]
  );
  const revert = React.useCallback(
    (messageId: string) => {
      chat.revert(messageId);
    },
    [chat]
  );

  const attachments = attachmentStatus(state, { readOnly, ...settings });
  const send = (prompt: string): boolean => {
    if (attachments.waiting) return false;
    if (!ready) {
      setView("settings");
      return false;
    }
    const finishStream = !readOnly && !settings.proposeEdits && settings.trackChanges && settings.streamEdits
      ? onStartTrackedStream() : undefined;
    void chat.send(prompt, config, {
      readOnly,
      streamEdits: settings.streamEdits,
      proposeEdits: settings.proposeEdits,
      trackChanges: settings.trackChanges,
    }).finally(finishStream);
    return true;
  };

  // With "Follow the assistant" on, the document keeps what the assistant is
  // doing on screen. It goes to each paragraph being written as it is begun,
  // and again when one grows off the bottom, and it goes to an edit that
  // arrives whole when it lands. Asking to see a block that is showing moves
  // nothing, so this can be asked after every piece. Otherwise the page only
  // moves when the user moves it. The follower is asked either way, so that
  // switching this on does not go back to edits already made.
  const follow = React.useMemo(() => {
    const follower = createEditFollower();
    return (current: AgentChatState, on: boolean): void => {
      const block = follower.next(current);
      if (on && block) {
        chat.reveal(block);
      }
    };
  }, [chat]);
  React.useEffect(() => {
    follow(state, settings.followEdits);
  }, [follow, settings.followEdits, state]);

  return (
    <aside
      id="document-agent"
      aria-label="Assistant"
      className="flex min-h-0 w-[400px] max-w-[45vw] shrink-0 flex-col overflow-hidden border-s bg-background max-sm:absolute max-sm:inset-y-0 max-sm:end-0 max-sm:z-20 max-sm:w-full max-sm:max-w-full"
    >
      <div className="flex h-10 shrink-0 items-center gap-1.5 border-b ps-3 pe-1.5">
        {view === "settings" ? (
          <>
            <Button
              aria-label="Back to the conversation"
              className="-ms-1.5"
              onClick={() => setView("chat")}
              size="icon-sm"
              variant="ghost"
            >
              <HugeiconsIcon icon={ArrowLeft02Icon} aria-hidden="true" />
            </Button>
            <h2 className="font-semibold text-[13px]">Assistant settings</h2>
          </>
        ) : (
          <>
            <AgentSymbol active={state.running}><img alt="" className="size-5 shrink-0 object-contain" src={clippyImage} /></AgentSymbol>
            <h2 className="font-semibold text-[13px]">Assistant</h2>
            <span className="min-w-0 truncate text-muted-foreground text-xs">
              {harnessInfo(settings.harness).label}
            </span>
          </>
        )}
        <div className="ms-auto flex shrink-0 gap-0.5">
          {view === "chat" ? (
            <>
              <HeaderButton
                disabled={state.messages.length === 0}
                label="New conversation"
                onClick={() => chat.reset()}
              >
                <HugeiconsIcon icon={Edit02Icon} aria-hidden="true" />
              </HeaderButton>
              <HeaderButton label="Settings" onClick={openSettings}>
                <HugeiconsIcon icon={SlidersHorizontalIcon} aria-hidden="true" />
              </HeaderButton>
            </>
          ) : null}
          <HeaderButton label="Close" onClick={onClose}>
            <HugeiconsIcon icon={Cancel01Icon} aria-hidden="true" />
          </HeaderButton>
        </div>
      </div>

      {view === "settings" ? (
        <AgentSettingsView
          keys={keys}
          onDone={() => setView("chat")}
          onKeyChange={onKeyChange}
          onSettingsChange={changeSettings}
          settings={settings}
        />
      ) : (
        <>
          {state.messages.length === 0 ? (
            <EmptyState
              onOpenSettings={openSettings}
              onSuggest={send}
              providerLabel={provider.label}
              ready={ready}
            />
          ) : (
            <div className="min-h-0 flex-1">
              <Transcript
                messages={state.messages}
                onOpenSettings={openSettings}
                onReveal={reveal}
                onRevert={revert}
                readOnly={readOnly}
                running={state.running}
                writing={state.writing}
              />
            </div>
          )}
          <Composer
            chat={chat}
            reference={state.reference}
            images={state.images}
            attachments={attachments}
            modelName={modelName}
            onOpenSettings={openSettings}
            onSend={send}
            onStop={() => chat.stop()}
            proposeEdits={settings.proposeEdits}
            onProposeEditsChange={proposeEdits => changeSettings({ ...settings, proposeEdits })}
            readOnly={readOnly}
            ready={ready}
            running={state.running}
          />
        </>
      )}
    </aside>
  );
});
