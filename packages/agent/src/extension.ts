import { initWasm } from "@extend-ai/react-docx-wasm";
import { createLiveEdits, type DocxStreamText, type DocxToolStreamEvent, type LiveEdits } from "./live-edit";
import type { DocxProposal } from "./proposal";
import { createDocxSession, type DocxSessionOptions } from "./session";
import type { DocxDocumentStore } from "./store";
import { callAgentTool, errorResult, listAgentTools, type AgentToolCallContext, type AgentToolResult } from "./tool";
import { createTurnTools, type DocxTools, type DocxToolsOptions } from "./tools";

export interface DocxAgentOptions extends DocxSessionOptions, DocxToolsOptions {
  /** Consecutive edits in this turn share one undo step. */
  turnId?: string;
  streaming?: boolean;
  signal?: AbortSignal;
  /** Receives newly shown text and its offset after the document updates. */
  onStreamText?: (addition: DocxStreamText) => void;
}

export interface DocxAgentStream extends Pick<LiveEdits, "flush" | "settle" | "getWriting" | "subscribe"> {
  handle(event: DocxToolStreamEvent): void;
}

export interface DocxAgent extends DocxTools {
  listTools(): ReturnType<typeof listAgentTools>;
  callTool(name: string, input: unknown, toolCallId?: string): Promise<AgentToolResult>;
  stream?: DocxAgentStream;
}

let nextTurn = 0;

// Reuse the review across turns, never the turn's tool IDs, signal or callbacks.
const reviews = new WeakMap<DocxDocumentStore, Map<string, DocxProposal>>();

function reviewKey(options: DocxAgentOptions): string {
  const stamp = typeof options.trackChanges === "object" ? options.trackChanges : undefined;
  const author = stamp?.author ?? "Assistant";
  return JSON.stringify([
    author,
    stamp?.date,
    options.commentAuthor ?? author,
    options.allowLoss === "all" ? "all" : [...(options.allowLoss ?? [])].sort(),
    options.operations && [...options.operations].sort(),
  ]);
}

function rememberReview(store: DocxDocumentStore, key: string, proposal: DocxProposal) {
  let open = reviews.get(store);
  if (!open) {
    open = new Map();
    reviews.set(store, open);
  }
  if (open.get(key) === proposal) return;
  open.set(key, proposal);
  const unsubscribe = proposal.subscribe(() => {
    if (proposal.status === "open") return;
    unsubscribe();
    if (open.get(key) === proposal) open.delete(key);
  });
}

/**
 * Creates tools for one model turn. Proposal turns on the same store with
 * matching authors and edit permissions continue the open review.
 */
export function createDocxAgent(store: DocxDocumentStore, options: DocxAgentOptions = {}): DocxAgent {
  const turnId = options.turnId ?? globalThis.crypto?.randomUUID?.() ?? `turn-${Date.now()}-${++nextTurn}`;
  const edits = options.readOnly ? "off" : options.edits ?? "apply";
  const session = createDocxSession(store, {
    readOnly: options.readOnly,
    allowLoss: options.allowLoss,
    trackChanges: edits === "propose" ? false : options.trackChanges,
  });
  const commentAuthor = options.commentAuthor ?? (typeof options.trackChanges === "object" ? options.trackChanges.author : undefined);
  const key = edits === "propose" ? reviewKey(options) : undefined;
  const kit = createTurnTools(session, {
    ...options, edits, commentAuthor,
    onProposal(proposal) {
      if (key !== undefined) rememberReview(store, key, proposal);
      store.agentRevisions?.stage(proposal, typeof options.trackChanges === "object" ? options.trackChanges : undefined, { allowLoss: options.allowLoss });
      options.onProposal?.(proposal);
    },
  }, key === undefined ? undefined : reviews.get(store)?.get(key));
  const live = options.streaming && edits === "apply" && !options.trackChanges
    ? createLiveEdits({ store, session, operations: options.operations, commentAuthor, tools: kit.tools, onText: options.onStreamText })
    : undefined;
  const calls = new Map<string, Promise<AgentToolResult>>();
  let settled = false;
  const settle = () => {
    settled = true;
    options.signal?.removeEventListener("abort", settle);
    live?.settle();
    calls.clear();
  };
  if (live && !options.signal?.aborted) {
    options.signal?.addEventListener("abort", settle, { once: true });
  }
  const tools = (live?.tools ?? kit.tools).map(tool => ({
    ...tool,
    execute(input: unknown, context?: AgentToolCallContext) {
      const id = context?.toolCallId;
      const previous = id === undefined ? undefined : calls.get(id);
      if (previous) return previous;
      const result = Promise.resolve().then(async () => {
        if ((tool.name === "docx_edit" || tool.name === "docx_insert_at_page") && (options.trackChanges || edits === "propose")) await initWasm();
        return settled || options.signal?.aborted
          ? errorResult("The turn was stopped.")
          : tool.execute(input, { ...context, turnId });
      });
      if (id !== undefined) calls.set(id, result);
      return result;
    },
  }));
  return {
    ...kit,
    tools,
    listTools: () => listAgentTools(tools),
    callTool: (name, input, toolCallId) => callAgentTool(tools, name, input, { toolCallId }),
    ...(live ? {
      stream: {
        handle(event: DocxToolStreamEvent) {
          if (settled || options.signal?.aborted) return;
          if (calls.has(event.id)) {
            if (event.type === "tool-abandoned") live.handle(event, turnId);
            return;
          }
          live.handle(event, turnId);
          if (event.type === "tool-abandoned" || event.type === "tool-result") {
            const result = event.type === "tool-result" ? event.result : errorResult("The tool call was abandoned.");
            calls.set(event.id, Promise.resolve(result));
          }
        },
        flush: live.flush,
        settle,
        getWriting: live.getWriting,
        subscribe: live.subscribe,
      },
    } : {}),
  };
}
