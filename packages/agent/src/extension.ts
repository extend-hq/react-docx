import { initWasm } from "@extend-ai/react-docx-wasm";
import { createLiveEdits, type DocxStreamText, type DocxToolStreamEvent, type LiveEdits } from "./live-edit";
import { createDocxSession, type DocxSessionOptions } from "./session";
import type { DocxDocumentStore } from "./store";
import { callAgentTool, errorResult, listAgentTools, type AgentToolCallContext, type AgentToolResult } from "./tool";
import { createDocxTools, type DocxTools, type DocxToolsOptions } from "./tools";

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

/** Creates document tools and optional live previews for a single model turn. */
export function createDocxAgent(store: DocxDocumentStore, options: DocxAgentOptions = {}): DocxAgent {
  const turnId = options.turnId ?? globalThis.crypto?.randomUUID?.() ?? `turn-${Date.now()}-${++nextTurn}`;
  const session = createDocxSession(store, options.edits === "propose" ? { ...options, trackChanges: false } : options);
  const edits = options.readOnly ? "off" : options.edits ?? "apply";
  const commentAuthor = options.commentAuthor ?? (typeof options.trackChanges === "object" ? options.trackChanges.author : undefined);
  const kit = createDocxTools(session, {
    ...options, edits, commentAuthor,
    onProposal(proposal) {
      store.agentRevisions?.stage(proposal, typeof options.trackChanges === "object" ? options.trackChanges : undefined, { allowLoss: options.allowLoss });
      options.onProposal?.(proposal);
    },
  });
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
