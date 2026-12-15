import { initWasm } from "@extend-ai/react-docx-wasm";
import { createLiveEdits, type DocxStreamText, type DocxToolStreamEvent, type LiveEdits } from "./live-edit";
import { createDocxProposal, type DocxProposal } from "./proposal";
import { acceptDocxTextInsertion, applyDocxOps } from "./apply";
import { findDocxBlock, indexDocxBlocks, storyOfBlock } from "./blocks";
import { paragraphText } from "./text";
import type { DocxOpError } from "./types";
import { createDocxSession, type DocxSessionOptions } from "./session";
import type { DocxDocumentStore } from "./store";
import { createToolTurn, type AgentToolSet } from "@extend-ai/agent-core";
import { errorResult } from "./tool";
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

export interface DocxAgent extends DocxTools, AgentToolSet {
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
    options.commentDate,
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

/** A host decision, deliberately unavailable through the model's tool schema. */
export function resolveDocxInsertionConflict(
  store: DocxDocumentStore,
  conflict: Required<Pick<DocxOpError, "block" | "insertions" | "replacement">>,
  options: Pick<DocxAgentOptions, "trackChanges" | "edits" | "turnId"> = {}
): { proposal?: DocxProposal } | undefined {
  if (store.getReadOnlyReason() || options.edits === "off") return;
  const { block, insertions, replacement } = conflict;
  if (!insertions.length || replacement.before === replacement.after) return;
  const current = store.getModel();
  const entry = findDocxBlock(indexDocxBlocks(current, storyOfBlock(block)), block);
  if (entry?.node.type !== "paragraph" || paragraphText(entry.node) !== replacement.before) return;
  const op = { op: "setText", block: entry.id, text: replacement.after } as const;
  const retry = applyDocxOps(current, [op]);
  if (retry.ok || !retry.error.insertions || retry.error.insertions.length !== insertions.length ||
      !retry.error.insertions.every((item, i) => item.id === insertions[i]?.id &&
        item.author === insertions[i]?.author && item.text === insertions[i]?.text)) return;
  let resolved = current;
  for (const insertion of insertions) {
    const next = acceptDocxTextInsertion(resolved, block, insertion);
    if (!next) return;
    resolved = next;
  }
  const propose = options.edits === "propose";
  const key = reviewKey(options);
  const open = propose ? reviews.get(store)?.get(key) : undefined;
  if (open && (open.touched.includes(entry.id) || !open.refresh().ok)) return;
  const checked = applyDocxOps(resolved, [...(open?.ops ?? []), op]);
  if (!checked.ok || checked.model === resolved) return;
  const author = typeof options.trackChanges === "object" ? options.trackChanges : undefined;
  let output = propose ? resolved : checked.model;
  if (!propose && options.trackChanges) {
    if (!store.agentRevisions) return;
    try {
      output = store.agentRevisions.record(resolved, checked.model, author ?? {});
    } catch {
      return;
    }
  }
  if (!store.commit(model => model === current ? output : undefined, {
    origin: "user", group: propose ? undefined : options.turnId,
    label: propose ? "Accept earlier insertion" : "Accept earlier insertion and edit",
  })) return;
  if (!propose) return {};
  const proposal = open ?? createDocxProposal(createDocxSession(store));
  const added = proposal.add([op]);
  if (!added.ok) {
    if (store.getModel() === resolved) store.undo();
    return;
  }
  rememberReview(store, key, proposal);
  store.agentRevisions?.stage(proposal, author);
  return { proposal };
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
  const commentDate = options.commentDate ?? (typeof options.trackChanges === "object" ? options.trackChanges.date : undefined);
  const key = edits === "propose" ? reviewKey(options) : undefined;
  const kit = createTurnTools(session, {
    ...options, edits, commentAuthor, commentDate,
    onProposal(proposal) {
      if (key !== undefined) rememberReview(store, key, proposal);
      store.agentRevisions?.stage(proposal, typeof options.trackChanges === "object" ? options.trackChanges : undefined, { allowLoss: options.allowLoss });
      options.onProposal?.(proposal);
    },
  }, key === undefined ? undefined : reviews.get(store)?.get(key));
  const live = options.streaming && edits === "apply" && !options.trackChanges
    ? createLiveEdits({
        store, session, operations: options.operations, commentAuthor, commentDate,
        imageAssets: options.imageAssets, tools: kit.tools, onText: options.onStreamText,
      })
    : undefined;
  const turn = createToolTurn();
  const settle = () => {
    turn.settle();
    options.signal?.removeEventListener("abort", settle);
    live?.settle();
  };
  if (live && !options.signal?.aborted) {
    options.signal?.addEventListener("abort", settle, { once: true });
  }
  const bound = turn.bind(live?.tools ?? kit.tools, async (tool, input, context) => {
    if ((tool.name === "docx_edit" || tool.name === "docx_insert_at_page") && (options.trackChanges || edits === "propose")) {
      await initWasm();
    }
    if (options.signal?.aborted) return errorResult("The turn was stopped.");
    return turn.cancellation(context.toolCallId) ?? tool.execute(input, { ...context, turnId });
  });
  return {
    ...kit,
    ...bound,
    instructions: kit.instructions + (edits !== "apply" ? "" : options.trackChanges
      ? "\nTrack Changes is on. Supported edits are recorded as Word revisions. Other edits apply directly and are reported as untracked. Review actions update existing changes or comments."
      : "\nDirect edits are untracked. If asked for redlines or tracked changes, ask the user to enable proposals or change tracking before editing."),
    ...(live ? {
      stream: {
        handle(event: DocxToolStreamEvent) {
          if (!options.signal?.aborted && turn.observe(event)) live.handle(event, turnId);
        },
        flush: live.flush,
        settle,
        getWriting: live.getWriting,
        subscribe: live.subscribe,
      },
    } : {}),
  };
}
