import {
  createDocxSession,
  createDocxAgent,
  resolveDocxInsertionConflict,
  type LiveEditWriting,
  type DocxStreamText,
  findDocxBlock,
  indexDocxBlocks,
  paragraphText,
  type AgentToolResult,
  type DocxBlockId,
  type DocxBlockIndex,
  type DocxDocumentStore,
  type DocxProposal,
  type DocxOpError,
} from "@extend-ai/react-docx/agent";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { createImageAttachments, type ChatImage } from "./image-attachments";
import {
  AgentHarnessError,
  type AgentConversation,
  type AgentErrorKind,
  type AgentHarnessId,
  type AgentHarnessModule,
  type AgentModelConfig,
  type AgentStopReason,
  type AgentTurnEvent,
} from "./types";

/**
 * The conversation the assistant panel shows, and the one place that runs a
 * turn: it gives the model the document tools, turns what comes back into
 * messages, and keeps what is needed to take a turn's edits out again.
 *
 * It knows nothing about React or about any one SDK.
 */

export type ChatToolState =
  /** The model is still writing the call's input. */
  | "input"
  | "running"
  | "done"
  /** The tool ran and reported an error, which the model was shown. */
  | "failed"
  /** The call never ran: the turn was stopped or the reply was cut off. */
  | "abandoned";

export interface ChatTextPart {
  type: "text";
  text: string;
}

export interface ChatReasoningPart {
  type: "reasoning";
  text: string;
  /** False while the model is still thinking this thought. */
  done: boolean;
}

export interface ChatToolPart {
  type: "tool";
  id: string;
  name: string;
  /** The call's input as JSON text, as far as it has arrived. */
  inputText: string;
  input?: unknown;
  result?: AgentToolResult;
  state: ChatToolState;
}

export type ChatPart = ChatTextPart | ChatReasoningPart | ChatToolPart;

export interface ChatChange {
  block: DocxBlockId;
  change: "changed" | "created" | "removed";
  /**
   * The start of the block's text, to name it by: as it reads now, or as it
   * read before the turn for a block the turn removed.
   */
  preview: string;
}

export interface ChatUserMessage {
  id: string;
  role: "user";
  text: string;
  referenceName?: string;
  imageNames?: string[];
  /** The note on the user's selection and screen that went with the message. */
  context?: string;
}

export interface ChatConflict extends Required<Pick<DocxOpError, "block" | "insertions" | "replacement">> {
  propose: boolean;
  decide(accept: boolean): void;
  decision?: string;
}

export interface ChatAssistantMessage {
  id: string;
  role: "assistant";
  turnId: string;
  harness: AgentHarnessId;
  model: string;
  parts: ChatPart[];
  status: "working" | "done" | "stopped" | "failed";
  stopReason?: AgentStopReason;
  error?: { kind: AgentErrorKind; message: string };
  usage?: { inputTokens: number; outputTokens: number };
  /** What the turn came to in the document, block by block. */
  changes: ChatChange[];
  proposal?: DocxProposal;
  proposalDecision?: string;
  conflicts?: ChatConflict[];
  /** The user took this turn's changes out again. */
  reverted: boolean;
  /**
   * The document this turn worked on is no longer the one that is open, so
   * its changes can be neither shown in the document nor taken out of it.
   */
  detached: boolean;
}

/** A line between messages, such as where a new conversation began. */
export interface ChatNote {
  id: string;
  role: "note";
  text: string;
}

export type ChatMessage = ChatUserMessage | ChatAssistantMessage | ChatNote;

export interface AgentChatState {
  messages: readonly ChatMessage[];
  running: boolean;
  reference?: { name: string; status: "loading" | "ready" | "failed" };
  images?: readonly ChatImage[];
  /** Blocks being written into the document right now, per tool call. */
  writing: readonly LiveEditWriting[];
}

export interface AgentChatOptions {
  store: DocxDocumentStore;
  loadHarness(id: AgentHarnessId): Promise<AgentHarnessModule>;
  /** What to call each harness and model in notes. */
  describe?(config: AgentModelConfig): string;
}

export interface AgentTurnOptions {
  /** The assistant may read the document but not change it. */
  readOnly: boolean;
  /** Show added paragraphs in the document while they are being written. */
  streamEdits: boolean;
  proposeEdits?: boolean;
  trackChanges?: boolean;
}

export interface AgentChat {
  getState(): AgentChatState;
  attachReference(source?: { name: string; load(signal: AbortSignal): Promise<DocModel> }): Promise<void>;
  attachImages(files: readonly File[]): Promise<void>;
  removeImage(id: string): void;
  onStreamText(listener: (addition: DocxStreamText) => void): () => void;
  subscribe(listener: () => void): () => void;
  /** Runs one turn. Resolves when it is over, however it ended. */
  send(
    prompt: string,
    config: AgentModelConfig,
    options: AgentTurnOptions
  ): Promise<void>;
  stop(): void;
  /** Forgets the conversation. The document stays as it is. */
  reset(): void;
  /** Takes a turn's changes out of the document, leaving later ones alone. */
  revert(messageId: string): boolean;
  /** Scrolls a block into view. */
  reveal(block: DocxBlockId): boolean;
  /**
   * The text the user has selected in the document, which a message sent now
   * would point the model at. Nothing when there is only a caret.
   */
  getSelection(): string | undefined;
  /** Stops a running turn and stops listening to the document. */
  dispose(): void;
}

const isEditTool = (name: string) => name === "docx_edit" || name === "docx_insert_at_page";

export function attachmentStatus(
  { reference, images }: Pick<AgentChatState, "reference" | "images">,
  turn: Pick<AgentTurnOptions, "readOnly" | "proposeEdits" | "trackChanges">
): { waiting: boolean; notice?: string } {
  let notice: string | undefined;
  if (images?.length) {
    if (turn.readOnly) notice = "Remove the images or enable editing to send this message.";
    else if (turn.trackChanges && !turn.proposeEdits) {
      notice = "To insert images, enable Propose edits or turn off Track direct edits in settings.";
    }
  }
  return {
    notice,
    waiting: !!notice || (!!reference && reference.status !== "ready") ||
      !!images?.some(image => image.status !== "ready"),
  };
}

// How often the panel is told about text that is streaming in.
const NOTIFY_INTERVAL_MS = 40;

let nextId = 0;
function newId(prefix: string): string {
  nextId += 1;
  const random =
    typeof crypto !== "undefined" && "randomUUID" in crypto
      ? crypto.randomUUID()
      : `${Date.now().toString(36)}-${nextId}`;
  return `${prefix}-${random}`;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

type TouchedBlock = Pick<ChatChange, "block" | "change">;

/** The blocks a tool result says the call changed, if it says. */
function changesIn(result: AgentToolResult): TouchedBlock[] {
  const touched = result.structuredContent?.touched;
  if (!Array.isArray(touched)) {
    return [];
  }
  return touched.filter(
    (entry): entry is TouchedBlock =>
      isRecord(entry) &&
      typeof entry.block === "string" &&
      (entry.change === "changed" ||
        entry.change === "created" ||
        entry.change === "removed")
  );
}

/**
 * The blocks a finished edit call left changed or added, in the order the
 * tool reported them. Undefined for anything else: a part that is not an edit
 * call, or a call that has not finished or did not go through.
 */
export function editedBlocks(part: ChatPart): DocxBlockId[] | undefined {
  if (
    part.type !== "tool" ||
    !isEditTool(part.name) ||
    part.state !== "done" ||
    !part.result ||
    part.result.structuredContent?.proposed === true
  ) {
    return undefined;
  }
  return changesIn(part.result)
    .filter((entry) => entry.change !== "removed")
    .map((entry) => entry.block);
}

const PREVIEW_LENGTH = 80;

/** A few words to name a block by in the panel. */
function previewOf(index: DocxBlockIndex, block: DocxBlockId): string {
  const entry = findDocxBlock(index, block);
  const node = entry?.node;
  if (!node) {
    return "";
  }
  const story = entry.story?.location.story;
  const location = story === "textBox" ? "Text box" : story && story[0].toUpperCase() + story.slice(1);
  const text = [
    location,
    node.type === "table" ? "Table" : paragraphText(node).replace(/\s+/g, " ").trim() ||
      (node.children.some(child => child.type === "image") ? "Image" : ""),
  ].filter(Boolean).join(" · ");
  return text.length > PREVIEW_LENGTH
    ? `${text.slice(0, PREVIEW_LENGTH).trimEnd()}…`
    : text;
}

/**
 * Adds one call's changes to what the turn has come to so far. `now` is the
 * document as the call left it, `before` as it was when the turn began.
 */
function mergeChanges(
  existing: readonly ChatChange[],
  added: readonly TouchedBlock[],
  now: DocModel,
  before: DocModel | undefined
): ChatChange[] {
  if (added.length === 0) {
    return [...existing];
  }
  const net = new Map(existing.map((entry) => [entry.block, entry]));
  const nowIndex = indexDocxBlocks(now, "all");
  const beforeIndex = before ? indexDocxBlocks(before, "all") : undefined;
  for (const { block, change } of added) {
    const earlier = net.get(block);
    if (earlier?.change === "created") {
      if (change === "removed") {
        // Added and taken away again within the turn: no change at all.
        net.delete(block);
      } else {
        net.set(block, { ...earlier, preview: previewOf(nowIndex, block) });
      }
      continue;
    }
    net.set(block, {
      block,
      change,
      preview:
        change === "removed"
          ? beforeIndex
            ? previewOf(beforeIndex, block)
            : (earlier?.preview ?? "")
          : previewOf(nowIndex, block),
    });
  }
  return [...net.values()];
}

function describeFailure(error: unknown): {
  kind: AgentErrorKind;
  message: string;
} {
  if (error instanceof AgentHarnessError) {
    return { kind: error.kind, message: error.message };
  }
  return {
    kind: "other",
    message: error instanceof Error ? error.message : String(error),
  };
}

export function createAgentChat(options: AgentChatOptions): AgentChat {
  const { store } = options;
  // For looking at the document between turns. Each turn gets a session of
  // its own, made the way that turn is allowed to work.
  const viewSession = createDocxSession(store);

  let messages: ChatMessage[] = [];
  let state: AgentChatState = { messages, running: false, writing: [] };
  let reference: AgentChatState["reference"];
  let referenceModel: DocModel | undefined;
  let referenceLoad: AbortController | undefined;
  const clearReference = () => {
    referenceLoad?.abort();
    referenceLoad = undefined;
    reference = undefined;
    referenceModel = undefined;
  };
  const streamListeners = new Set<(addition: DocxStreamText) => void>();
  const listeners = new Set<() => void>();
  /** The document as it was when each turn began, for taking the turn back. */
  const bases = new Map<string, DocModel>();
  let conversation:
    | { key: string; value: AgentConversation }
    | undefined;
  let running:
    | { controller: AbortController; getWriting(): readonly LiveEditWriting[] }
    | undefined;
  /** Counts resets, so a turn that outlives one knows not to report. */
  let generation = 0;
  let notifyTimer: ReturnType<typeof setTimeout> | undefined;

  const publish = (): void => {
    if (notifyTimer !== undefined) {
      clearTimeout(notifyTimer);
      notifyTimer = undefined;
    }
    const images = attachments.items;
    state = {
      messages,
      ...(reference && { reference }),
      ...(images.length && { images }),
      running: running !== undefined,
      writing: running?.getWriting() ?? [],
    };
    for (const listener of [...listeners]) {
      listener();
    }
  };
  const attachments = createImageAttachments(publish);

  /** Tells the panel soon, so that a stream of small pieces is one update. */
  const publishSoon = (): void => {
    notifyTimer ??= setTimeout(() => {
      notifyTimer = undefined;
      publish();
    }, NOTIFY_INTERVAL_MS);
  };

  const replace = (
    id: string,
    update: (message: ChatAssistantMessage) => ChatAssistantMessage
  ): void => {
    messages = messages.map((message) =>
      message.id === id && message.role === "assistant"
        ? update(message)
        : message
    );
  };

  const pending = new Map<DocxProposal, { messageId: string; unsubscribe(): void }>();
  let decisions: string[] = [];
  const clearProposals = () => {
    for (const [proposal, { unsubscribe }] of pending) {
      unsubscribe();
      proposal.discard();
    }
    pending.clear();
    decisions = [];
  };

  const watchProposal = (proposal: DocxProposal, messageId: string) => {
    const previous = pending.get(proposal);
    if (previous) {
      previous.unsubscribe();
      replace(previous.messageId, message => ({ ...message, proposal: undefined }));
    }
    const unsubscribe = proposal.subscribe(() => {
      const { status, edits, acceptedIndices } = proposal.getSnapshot();
      if (status === "open") return;
      unsubscribe();
      pending.delete(proposal);
      const total = edits.length;
      const count = acceptedIndices.length;
      const quantity = total === 1 ? "edit" : `${total} edits`;
      const label = count > 0 && count < total
        ? `Accepted ${count} of ${total} edits`
        : `${status === "discarded" ? "Rejected" : "Accepted"} ${quantity}`;
      decisions.push(`${label}. Re-read the current document before relying on earlier proposed text.`);
      replace(messageId, current => ({ ...current, proposal: undefined, proposalDecision: label }));
      publish();
    });
    pending.set(proposal, { messageId, unsubscribe });
  };

  function conflictsFor(message: ChatAssistantMessage, turn: AgentTurnOptions) {
    const conflicts: ChatConflict[] = [];
    for (const part of message.parts) {
      if (part.type !== "tool" || part.name !== "docx_edit") continue;
      const refused = part.result?.structuredContent?.refused;
      if (!Array.isArray(refused)) continue;
      for (const error of refused as DocxOpError[]) {
        const { block, replacement, insertions } = error;
        if (!block || !replacement || !insertions?.length || conflicts.some(c => c.block === block)) continue;
        const conflict: ChatConflict = {
          block, replacement, insertions, propose: !!turn.proposeEdits,
          decide(accept) {
            const active = messages.find((m): m is ChatAssistantMessage => m.role === "assistant" && m.id === message.id);
            if (!active?.conflicts?.includes(conflict) || active.detached || active.reverted || running) return;
            let decision = "Kept the original text.";
            if (accept) {
              const result = resolveDocxInsertionConflict(store, conflict, {
                edits: conflict.propose ? "propose" : "apply", trackChanges: turn.trackChanges, turnId: message.turnId,
              });
              if (!result) decision = "This edit no longer fits. Ask for it again.";
              else {
                const { proposal } = result;
                if (proposal) watchProposal(proposal, message.id);
                replace(message.id, current => proposal ? { ...current, proposal, proposalDecision: undefined } : {
                  ...current,
                  changes: mergeChanges(current.changes, [{ block, change: "changed" }], store.getModel(), bases.get(message.turnId)),
                });
                decision = proposal ? "Accepted the earlier change and proposed the edit." : "Accepted the earlier change and applied the edit.";
              }
            }
            decisions.push(`${decision} Re-read ${block} before editing it again.`);
            replace(message.id, current => ({
              ...current,
              conflicts: current.conflicts?.map(c => c === conflict ? { ...c, decision } : c),
            }));
            publish();
          },
        };
        conflicts.push(conflict);
      }
    }
    return conflicts.length ? conflicts : undefined;
  }

  const applyEvent = (
    message: ChatAssistantMessage,
    event: AgentTurnEvent
  ): ChatAssistantMessage => {
    const parts = message.parts;
    const last = parts[parts.length - 1];
    const withPart = (index: number, part: ChatPart): ChatPart[] => {
      const next = [...parts];
      next[index] = part;
      return next;
    };
    const toolAt = (id: string): number =>
      parts.findIndex((part) => part.type === "tool" && part.id === id);
    /** A thought is over once anything else follows it. */
    const closed = (): ChatPart[] =>
      last?.type === "reasoning" && !last.done
        ? withPart(parts.length - 1, { ...last, done: true })
        : parts;

    switch (event.type) {
      case "text": {
        if (!event.delta) {
          return message;
        }
        return last?.type === "text"
          ? {
              ...message,
              parts: withPart(parts.length - 1, {
                ...last,
                text: last.text + event.delta,
              }),
            }
          : {
              ...message,
              parts: [...closed(), { type: "text", text: event.delta }],
            };
      }
      case "reasoning": {
        if (!event.delta) {
          return message;
        }
        return last?.type === "reasoning" && !last.done
          ? {
              ...message,
              parts: withPart(parts.length - 1, {
                ...last,
                text: last.text + event.delta,
              }),
            }
          : {
              ...message,
              parts: [
                ...parts,
                { type: "reasoning", text: event.delta, done: false },
              ],
            };
      }
      case "tool-start":
        return {
          ...message,
          parts: [
            ...closed(),
            {
              type: "tool",
              id: event.id,
              name: event.name,
              inputText: "",
              state: "input",
            },
          ],
        };
      case "tool-input-delta":
      case "tool-input":
      case "tool-abandoned":
      case "tool-result": {
        const at = toolAt(event.id);
        const tool = parts[at];
        if (tool?.type !== "tool") {
          return message;
        }
        if (event.type === "tool-input-delta") {
          return {
            ...message,
            parts: withPart(at, {
              ...tool,
              inputText: tool.inputText + event.delta,
            }),
          };
        }
        if (event.type === "tool-input") {
          return {
            ...message,
            parts: withPart(at, {
              ...tool,
              input: event.input,
              state: "running",
            }),
          };
        }
        if (event.type === "tool-abandoned") {
          return {
            ...message,
            parts: withPart(at, { ...tool, state: "abandoned" }),
          };
        }
        return {
          ...message,
          parts: withPart(at, {
            ...tool,
            result: event.result,
            state: event.result.isError ? "failed" : "done",
          }),
          changes:
            isEditTool(tool.name) && event.result.structuredContent?.proposed !== true
              ? mergeChanges(
                  message.changes,
                  changesIn(event.result),
                  store.getModel(),
                  bases.get(message.turnId)
                )
              : message.changes,
        };
      }
      case "usage":
        return {
          ...message,
          usage: {
            inputTokens: event.inputTokens,
            outputTokens: event.outputTokens,
          },
        };
    }
  };

  // Another file was opened. Nothing said so far is about it, and the block
  // ids the model has learned name nothing in it, so the conversation with
  // the model ends here. What was said stays on screen.
  const stopListening = viewSession.subscribe((event) => {
    if (event.origin !== "load") {
      return;
    }
    running?.controller.abort();
    conversation?.value.reset();
    conversation = undefined;
    bases.clear();
    clearProposals();
    clearReference();
    attachments.clear();
    if (messages.length === 0) {
      if (state.reference || state.images) publish();
      return;
    }
    messages = [
      ...messages.map((message) =>
        message.role === "assistant" && !message.detached
          ? { ...message, proposal: undefined, detached: true }
          : message
      ),
      {
        id: newId("note"),
        role: "note",
        text: "Another document was opened. The assistant starts afresh here.",
      },
    ];
    publish();
  });

  /** Leaves no part of a turn that is over looking as if it were under way. */
  const settled = (message: ChatAssistantMessage): ChatPart[] =>
    message.parts.map((part) =>
      part.type === "reasoning" && !part.done
        ? { ...part, done: true }
        : part.type === "tool" &&
            (part.state === "input" || part.state === "running")
          ? { ...part, state: "abandoned" }
          : part
    );

  return {
    getState: () => state,
    attachImages: attachments.add,
    removeImage: attachments.remove,
    async attachReference(source) {
      clearReference();
      if (!source) {
        publish();
        return;
      }
      const controller = new AbortController();
      referenceLoad = controller;
      reference = { name: source.name, status: "loading" };
      publish();
      try {
        const model = await source.load(controller.signal);
        if (controller.signal.aborted) return;
        referenceModel = model;
        reference = { name: source.name, status: "ready" };
      } catch {
        if (controller.signal.aborted) return;
        reference = { name: source.name, status: "failed" };
      }
      referenceLoad = undefined;
      publish();
    },
    onStreamText(listener) {
      streamListeners.add(listener);
      return () => { streamListeners.delete(listener); };
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },

    async send(prompt, config, turn) {
      const text = prompt.trim();
      if (!text || running || attachmentStatus(state, turn).waiting) {
        return;
      }
      const images = attachments.items;
      const turnId = newId("turn");
      const messageId = newId("assistant");
      const mine = generation;
      const controller = new AbortController();

      let updatedProposal: DocxProposal | undefined;
      const referenceName = reference?.name;
      const kit = createDocxAgent(store, {
        turnId,
        reference: referenceModel,
        imageAssets: images.length ? attachments.assets : undefined,
        readOnly: turn.readOnly,
        streaming: turn.streamEdits,
        trackChanges: turn.trackChanges,
        edits: turn.proposeEdits ? "propose" : "apply",
        onProposal: proposal => { updatedProposal = proposal; },
        signal: controller.signal,
        onStreamText: addition => { for (const listener of streamListeners) listener(addition); },
      });
      clearReference();
      attachments.clear();
      const live = kit.stream;
      // What the user is looking at goes in front of what they typed, in a
      // tag of its own so that the model can tell the two apart.
      const note = kit.getContext();
      const assets = images.length
        ? `The attached images in order are ${images.map(image => image.id).join(", ")}. Use image.assetId to insert or replace an image. You cannot see its contents.`
        : undefined;
      const contextText = [...decisions, note, assets].filter(Boolean).join("\n");
      decisions = [];
      const context = contextText ? `<document_context>\n${contextText}\n</document_context>` : undefined;
      const stopFollowing = live?.subscribe(publishSoon);
      if (!turn.proposeEdits) bases.set(turnId, store.getModel());
      running = { controller, getWriting: () => live?.getWriting() ?? [] };

      // A conversation is kept in its harness's own format, and a provider
      // may refuse a history that another model, or another server, wrote.
      // So a change of any of these starts a new one, and the panel says so.
      const key = [
        config.harness,
        config.provider,
        config.model,
        config.baseURL ?? "",
        config.openaiApi ?? "",
      ].join("\n");
      const startsAfresh = conversation !== undefined && conversation.key !== key;
      messages = [
        ...messages,
        ...(startsAfresh
          ? [
              {
                id: newId("note"),
                role: "note" as const,
                text: `Now using ${options.describe?.(config) ?? config.model}. It has not seen the messages above.`,
              },
            ]
          : []),
        {
          id: newId("user"),
          role: "user",
          text,
          ...(referenceName && { referenceName }),
          ...(images.length && { imageNames: images.map(image => image.name) }),
          ...(note === undefined ? {} : { context: note }),
        },
        {
          id: messageId,
          role: "assistant",
          turnId,
          harness: config.harness,
          model: config.model,
          parts: [],
          status: "working",
          changes: [],
          reverted: false,
          detached: false,
        },
      ];
      publish();

      const finish = (
        update: (message: ChatAssistantMessage) => Partial<ChatAssistantMessage>
      ): void => {
        // Whatever the turn was still writing into the document will not be
        // finished now. This is a no-op after a turn that ran to its end.
        live?.settle();
        stopFollowing?.();
        if (running?.controller === controller) {
          running = undefined;
        }
        const proposal = updatedProposal?.status === "open" ? updatedProposal : undefined;
        if (mine !== generation) {
          proposal?.discard();
          return;
        }
        const attached = messages.some(m => m.id === messageId && m.role === "assistant" && !m.detached);
        if (proposal && attached) watchProposal(proposal, messageId);
        else proposal?.discard();
        replace(messageId, (message) => ({
          ...message,
          ...(proposal && attached ? { proposal } : {}),
          conflicts: attached && !turn.readOnly ? conflictsFor(message, turn) : undefined,
          parts: settled(message),
          ...update(message),
        }));
        publish();
      };

      try {
        if (!conversation || conversation.key !== key) {
          const harness = await options.loadHarness(config.harness);
          if (controller.signal.aborted) {
            throw new DOMException("The turn was stopped.", "AbortError");
          }
          conversation = { key, value: harness.createConversation() };
        }
        const result = await conversation.value.send({
          config,
          system: kit.instructions +
            "\nFor redaction, tell the user to inspect Review → Export text copy for a separate text-only Word document after resolving proposals. Download preserves the original package.",
          prompt: text,
          ...(context === undefined ? {} : { context }),
          tools: kit.tools,
          turnId,
          signal: controller.signal,
          onEvent(event) {
            if (event.type !== "text" && event.type !== "reasoning" && event.type !== "usage") {
              live?.handle(event);
            }
            if (mine !== generation) {
              return;
            }
            replace(messageId, (message) => applyEvent(message, event));
            // The beginning and end of a tool call are worth showing at
            // once. Text and tool input arrive in a stream of small pieces.
            if (
              event.type === "text" ||
              event.type === "reasoning" ||
              event.type === "tool-input-delta" ||
              event.type === "usage"
            ) {
              publishSoon();
            } else {
              publish();
            }
          },
        });
        finish(() => ({ status: "done", stopReason: result.stopReason }));
      } catch (error) {
        finish(() =>
          controller.signal.aborted
            ? { status: "stopped" }
            : { status: "failed", error: describeFailure(error) }
        );
      }
    },

    stop() {
      running?.controller.abort();
    },

    reset() {
      generation += 1;
      clearReference();
      attachments.clear();
      running?.controller.abort();
      running = undefined;
      conversation?.value.reset();
      conversation = undefined;
      bases.clear();
      clearProposals();
      messages = [];
      publish();
    },

    revert(messageId) {
      const message = messages.find(
        (candidate): candidate is ChatAssistantMessage =>
          candidate.id === messageId && candidate.role === "assistant"
      );
      const base = message ? bases.get(message.turnId) : undefined;
      if (
        !message ||
        !base ||
        message.status === "working" ||
        message.reverted ||
        message.detached
      ) {
        return false;
      }
      const changed = viewSession.revert(
        base,
        message.changes.map((entry) => entry.block),
        { origin: "user", label: "Undo assistant edit" }
      );
      if (changed) replace(messageId, (current) => ({ ...current, reverted: true }));
      publish();
      return changed;
    },

    reveal: (block) => viewSession.view?.reveal({ block }) ?? false,

    getSelection() {
      const selected = (viewSession.view?.getContext().selection ?? [])
        .map((target) => target.find)
        .filter((text): text is string => Boolean(text?.trim()));
      return selected.length > 0 ? selected.join("\n") : undefined;
    },

    dispose() {
      generation += 1;
      clearReference();
      attachments.clear();
      running?.controller.abort();
      running = undefined;
      clearProposals();
      stopListening();
      if (notifyTimer !== undefined) {
        clearTimeout(notifyTimer);
        notifyTimer = undefined;
      }
      listeners.clear();
    },
  };
}
