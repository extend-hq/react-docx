import { diffDocxBlocks, revertDocxBlocks } from "./diff";
import { runDocxEdit } from "./tools";
import { errorResult, type AgentTool, type AgentToolCallContext, type AgentToolResult } from "./tool";
import type { DocxDocumentStore } from "./store";
import type { DocxAgentSession, DocxBlockId, DocxNewParagraph, DocxOp } from "./types";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import {
  completeNumber,
  completeString,
  partialField,
  readPartialJson,
  type PartialJson,
} from "./partial-json";
export type DocxToolStreamEvent =
  | { type: "tool-start"; id: string; name: string }
  | { type: "tool-input-delta"; id: string; delta: string }
  | { type: "tool-input"; id: string; input: unknown }
  | { type: "tool-result"; id: string; result: AgentToolResult }
  | { type: "tool-abandoned"; id: string };

export interface DocxStreamText {
  block: DocxBlockId;
  /** Start of the new text in UTF-16 code units. */
  start: number;
  text: string;
}

export interface LiveEditsOptions {
  store: DocxDocumentStore;
  session: DocxAgentSession;
  /** The tools `createDocxTools` made, with edits applied directly. */
  tools: readonly AgentTool[];
  /** Runs `run` after `delayMs`. Returns a way to call that off. */
  schedule?: (run: () => void, delayMs: number) => () => void;
  now?: () => number;
  onText?: (addition: DocxStreamText) => void;
}

export interface LiveEditWriting {
  /** The tool call doing the writing. */
  toolCallId: string;
  /** The blocks it has added so far, in the order it added them. */
  blocks: DocxBlockId[];
}

export interface LiveEdits {
  /** The tools to hand to the harness in place of the ones passed in. */
  tools: AgentTool[];
  /** Every event of a turn goes through here, in order. */
  handle(event: DocxToolStreamEvent, turnId: string): void;
  /** Shows everything that has arrived so far, without waiting. */
  flush(): void;
  /**
   * For when a turn is over, however it ended: any call still being followed
   * will never run, so what it showed is taken back.
   */
  settle(): void;
  /** What is being written into the document right now. */
  getWriting(): readonly LiveEditWriting[];
  subscribe(listener: () => void): () => void;
}

const EDIT_TOOL = "docx_edit";
const ALIGNMENTS = ["left", "center", "right", "justify"] as const;
// Each update is a change to the document, and the page lays itself out
// again after it. They are spaced so that the page spends most of its time
// free: at least this far apart, and further when updates turn out slow.
const MIN_INTERVAL_MS = 40;
const MAX_INTERVAL_MS = 400;
const INTERVAL_PER_COST = 3;

type Anchor = { after: DocxBlockId } | { before: DocxBlockId } | { end: true };

interface ShownParagraph {
  id: DocxBlockId;
  text: string;
  heading: DocxNewParagraph["heading"];
  align: DocxNewParagraph["align"];
}

interface ShownInsert {
  anchorKey: string;
  blocks: ShownParagraph[];
  /** The preview could not keep up with the document. It is left as it is. */
  broken: boolean;
}

interface FollowedCall {
  id: string;
  turnId: string;
  /** The call's input so far, as JSON text. */
  text: string;
  /** More has arrived than is showing. */
  behind: boolean;
  /** The document as it was before anything of this call was shown. */
  base: DocModel | undefined;
  observed?: DocModel;
  conflicts: Set<DocxBlockId>;
  detached?: boolean;
  /** By the op's place in the call's list of edits. */
  inserts: Map<number, ShownInsert>;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function anchorOf(op: PartialJson): Anchor | undefined {
  for (const key of ["after", "before"] as const) {
    const value = partialField(op, key);
    // Some models write null for a field they mean to leave out.
    if (value === undefined || value.type === "null") {
      continue;
    }
    const id = completeString(value);
    if (id === undefined) {
      // Still arriving. Half an id names some other block, or none.
      return undefined;
    }
    return key === "after" ? { after: id } : { before: id };
  }
  return { end: true };
}

function anchorKey(anchor: Anchor): string {
  return "after" in anchor
    ? `after:${anchor.after}`
    : "before" in anchor
      ? `before:${anchor.before}`
      : "end";
}

interface ParagraphSoFar {
  text: string;
  /** Whether all of the text has arrived. */
  whole: boolean;
  heading: DocxNewParagraph["heading"];
  align: DocxNewParagraph["align"];
}

const wordSegmenter = typeof Intl.Segmenter === "function"
  ? new Intl.Segmenter(undefined, { granularity: "word" })
  : undefined;

/** Prefix ready to display while a provider is still delivering a string. */
export function streamingTextPrefix(text: string, shown = 0): string {
  if (!text || /\s$/u.test(text)) return text;
  const last = wordSegmenter?.segment(text).containing(text.length - 1);
  const start = last ? (last.isWordLike ? last.index : text.length)
    : /[\p{L}\p{M}\p{N}_]+$/u.exec(text)?.index ?? text.length;
  // Let long uninterrupted tokens progress in bounded chunks.
  let end = start + Math.floor((text.length - start) / 48) * 48;
  if (end > 0 && /[\uD800-\uDBFF]/.test(text[end - 1]!)) end--;
  return text.slice(0, Math.max(shown, end));
}

function paragraphSoFar(item: PartialJson, shown: number): ParagraphSoFar | undefined {
  const text = partialField(item, "text");
  if (text?.type !== "string") {
    return undefined;
  }
  const heading = completeNumber(partialField(item, "heading"));
  const align = completeString(partialField(item, "align"));
  return {
    text: text.complete ? text.value : streamingTextPrefix(text.value, shown),
    whole: text.complete,
    // 0 is how the edit tool spells "body text".
    heading:
      heading !== undefined &&
      Number.isInteger(heading) &&
      heading >= 1 &&
      heading <= 9
        ? heading as DocxNewParagraph["heading"]
        : undefined,
    align: ALIGNMENTS.find(candidate => candidate === align),
  };
}

export function createLiveEdits(options: LiveEditsOptions): LiveEdits {
  const { store, session } = options;
  const now = options.now ?? (() => performance.now());
  const schedule =
    options.schedule ??
    ((run, delayMs) => {
      const timer = setTimeout(run, delayMs);
      return () => clearTimeout(timer);
    });
  const edit = options.tools.find((tool) => tool.name === EDIT_TOOL);

  const calls = new Map<string, FollowedCall>();
  const listeners = new Set<() => void>();
  let writing: readonly LiveEditWriting[] = [];
  let stopWatching: (() => void) | undefined;
  let cancelScheduled: (() => void) | undefined;
  let lastShownAt = Number.NEGATIVE_INFINITY;
  let lastCostMs = 0;

  const shownIds = (call: FollowedCall): DocxBlockId[] =>
    [...call.inserts.values()].flatMap((insert) =>
      insert.blocks.map((block) => block.id)
    );

  const announce = (): void => {
    if (!calls.size) {
      stopWatching?.();
      stopWatching = undefined;
    }
    const next = [...calls.values()]
      .filter(call => !call.detached && !call.conflicts.size)
      .map((call) => ({ toolCallId: call.id, blocks: shownIds(call) }))
      .filter((entry) => entry.blocks.length > 0);
    if (
      next.length === writing.length &&
      next.every(
        (entry, at) =>
          entry.toolCallId === writing[at]!.toolCallId &&
          entry.blocks.length === writing[at]!.blocks.length &&
          entry.blocks.every((id, index) => id === writing[at]!.blocks[index])
      )
    ) {
      return;
    }
    writing = next;
    for (const listener of [...listeners]) {
      listener();
    }
  };

  // Everything a call shows, and the edit it ends in, is one undo step
  // together with the rest of its turn. The label is what the editor's status
  // line says. Without one, taking a preview back would be announced there as
  // a discarded edit, in the middle of an edit that is going well.
  const applyOptions = (call: FollowedCall) =>
    ({ origin: "agent", group: call.turnId, label: "Assistant edit" }) as const;

  const checkPreview = (call: FollowedCall): void => {
    const current = store.getModel();
    if (call.observed && call.observed !== current) {
      const diff = diffDocxBlocks(call.observed, current);
      const touched = new Set([...diff.changed, ...diff.removed]);
      for (const id of shownIds(call)) {
        if (touched.has(id)) call.conflicts.add(id);
      }
    }
    call.observed = current;
  };

  const takeBack = (call: FollowedCall, ids: readonly DocxBlockId[]): void => {
    if (!call.detached && ids.length && call.base) {
      checkPreview(call);
      session.revert(call.base, ids.filter(id => !call.conflicts.has(id)), applyOptions(call));
      call.observed = store.getModel();
    }
  };

  const showInsert = (
    call: FollowedCall,
    index: number,
    anchor: Anchor,
    items: readonly PartialJson[]
  ): void => {
    const key = anchorKey(anchor);
    let insert = call.inserts.get(index);
    if (insert && insert.anchorKey !== key) {
      // Where the paragraphs go arrived after their text had begun, so what
      // is showing is in the wrong place.
      takeBack(
        call,
        insert.blocks.map((block) => block.id)
      );
      insert = undefined;
    }
    if (!insert) {
      insert = { anchorKey: key, blocks: [], broken: false };
      call.inserts.set(index, insert);
    }
    if (insert.broken) {
      return;
    }

    const ops: DocxOp[] = [];
    const added: ParagraphSoFar[] = [];
    const updates: Array<{ shown: ShownParagraph; paragraph: ParagraphSoFar }> = [];
    for (let at = 0; at < items.length; at += 1) {
      const shown = insert.blocks[at];
      const paragraph = paragraphSoFar(items[at]!, shown?.text.length ?? 0);
      if (!paragraph || (!paragraph.text && !paragraph.whole)) break;
      if (!shown) {
        added.push(paragraph);
        continue;
      }
      if (shown.text !== paragraph.text) {
        ops.push({ op: "setText", block: shown.id, text: paragraph.text });
      }
      if (shown.heading !== paragraph.heading || shown.align !== paragraph.align) {
        ops.push({
          op: "setParagraphStyle",
          block: shown.id,
          ...(shown.heading === paragraph.heading ? {} : { heading: paragraph.heading ?? null }),
          ...(shown.align === paragraph.align ? {} : { align: paragraph.align ?? null }),
        });
      }
      if (shown.text !== paragraph.text || shown.heading !== paragraph.heading || shown.align !== paragraph.align) {
        updates.push({ shown, paragraph });
      }
    }
    if (added.length) {
      const previous = insert.blocks.at(-1);
      ops.push({
        op: "insertParagraphs",
        ...(previous ? { after: previous.id } : "end" in anchor ? {} : anchor),
        paragraphs: added.map(({ text, heading, align }) => ({ text, heading, align })),
      });
    }
    if (!ops.length) return;
    call.base ??= session.getModel();
    const result = session.apply(ops, applyOptions(call));
    if (!result.ok) {
      insert.broken = true;
      return;
    }
    call.observed = store.getModel();
    const additions: DocxStreamText[] = [];
    for (const { shown, paragraph } of updates) {
      if (paragraph.text.length > shown.text.length && paragraph.text.startsWith(shown.text)) {
        additions.push({ block: shown.id, start: shown.text.length, text: paragraph.text.slice(shown.text.length) });
      }
      Object.assign(shown, { text: paragraph.text, heading: paragraph.heading, align: paragraph.align });
    }
    const ids = result.results.at(-1)?.created ?? [];
    added.forEach(({ text, heading, align }, at) => {
      const id = ids[at]!;
      insert.blocks.push({ id, text, heading, align });
      if (text) additions.push({ block: id, start: 0, text });
    });
    for (const addition of additions) {
      try {
        options.onText?.(addition);
      } catch (error) {
        queueMicrotask(() => { throw error; });
      }
    }
  };

  /** Brings what is showing up to `input`, as far as `input` goes. */
  const show = (call: FollowedCall, input: PartialJson | undefined): void => {
    checkPreview(call);
    if (call.conflicts.size || call.detached) return;
    const ops = partialField(input, "ops");
    if (ops?.type !== "array") {
      return;
    }
    ops.items.forEach((op, index) => {
      if (completeString(partialField(op, "op")) !== "insertParagraphs") {
        return;
      }
      const paragraphs = partialField(op, "paragraphs");
      const anchor = anchorOf(op);
      if (paragraphs?.type !== "array" || !anchor) {
        return;
      }
      showInsert(call, index, anchor, paragraphs.items);
    });
  };

  const flush = (): void => {
    cancelScheduled?.();
    cancelScheduled = undefined;
    const started = now();
    let shown = false;
    for (const call of [...calls.values()]) {
      if (!call.behind) {
        continue;
      }
      call.behind = false;
      show(call, readPartialJson(call.text));
      shown = true;
    }
    if (shown) {
      lastShownAt = now();
      lastCostMs = lastShownAt - started;
      announce();
    }
  };

  const flushSoon = (): void => {
    if (cancelScheduled) {
      return;
    }
    const interval = Math.min(
      MAX_INTERVAL_MS,
      Math.max(MIN_INTERVAL_MS, lastCostMs * INTERVAL_PER_COST)
    );
    const wait = Math.max(0, lastShownAt + interval - now());
    cancelScheduled = schedule(() => {
      cancelScheduled = undefined;
      flush();
    }, wait);
  };

  const abandon = (call: FollowedCall): void => {
    calls.delete(call.id);
    takeBack(call, shownIds(call));
  };

  /**
   * The input of a call, with each insert that is showing in full given the
   * ids its paragraphs are showing under, so that the blocks the user has
   * been watching are the blocks the edit makes.
   */
  const pinned = (call: FollowedCall, input: unknown): unknown => {
    if (!isRecord(input) || !Array.isArray(input.ops)) {
      return input;
    }
    return {
      ...input,
      ops: input.ops.map((op: unknown, index: number) => {
        const insert = call.inserts.get(index);
        return insert &&
          !insert.broken &&
          insert.blocks.length > 0 &&
          isRecord(op) &&
          op.op === "insertParagraphs" &&
          op.ids === undefined &&
          Array.isArray(op.paragraphs) &&
          op.paragraphs.length === insert.blocks.length
          ? { ...op, ids: insert.blocks.map((block) => block.id) }
          : op;
      }),
    };
  };

  const run = async (
    tool: AgentTool,
    call: FollowedCall,
    input: unknown,
    context: AgentToolCallContext | undefined
  ): Promise<AgentToolResult> => {
    checkPreview(call);
    if (call.detached) return errorResult("A different document is open. Read it before editing.");
    if (call.conflicts.size) {
      takeBack(call, shownIds(call));
      return errorResult("The preview was edited while this call was streaming. Read the document before retrying.");
    }
    let json: string | undefined;
    try {
      json = JSON.stringify(input);
    } catch {
      // Validation of non-JSON input belongs to the tool.
    }
    if (json && (call.behind || !call.base || json !== call.text)) {
      show(call, readPartialJson(json));
    }
    const ids = shownIds(call);
    const base = call.base;
    if (ids.length === 0 || !base) {
      return tool.execute(input, context);
    }

    // The edit is worked out on the side, on the document as it would be
    // without the preview, by the code the edit tool itself runs.
    const { model: made, result } = runDocxEdit(
      revertDocxBlocks(session.getModel(), base, ids),
      pinned(call, input),
      session.allowLoss === undefined ? {} : { allowLoss: session.allowLoss }
    );

    // One step from what is showing to what the edit made.
    if (!store.commit(() => made, applyOptions(call)) && store.getModel() !== made) {
      return errorResult(store.getReadOnlyReason() ?? "The document could not accept the edit.");
    }
    // Worked out on no store, a report of edits lacks the one thing the
    // tool's own would have: the revision the document is now at.
    const report = result.structuredContent;
    return isRecord(report) && "applied" in report
      ? {
          ...result,
          structuredContent: { ...report, revision: store.getRevision() },
        }
      : result;
  };

  const tools = options.tools.map((tool): AgentTool => {
    if (tool !== edit) {
      return tool;
    }
    return {
      ...tool,
      async execute(input, context) {
        const id = context?.toolCallId;
        let call = typeof id === "string" ? calls.get(id) : undefined;
        if (!call && typeof id !== "string" && calls.size === 1) {
          // A harness that does not say which call this is. With one call
          // being followed there is nothing to mix up.
          call = [...calls.values()][0];
        }
        if (!call) {
          // No telling which preview this call would replace, so none stays.
          if (typeof id !== "string") {
            [...calls.values()].forEach(abandon);
            announce();
          }
          return tool.execute(input, context);
        }
        calls.delete(call.id);
        try {
          return await run(tool, call, input, context);
        } catch (error) {
          takeBack(call, shownIds(call));
          throw error;
        } finally {
          announce();
        }
      },
    };
  });

  return {
    tools,
    handle(event, turnId) {
      if (!edit) {
        return;
      }
      if (event.type === "tool-start") {
        if (event.name === EDIT_TOOL && !calls.has(event.id)) {
          calls.set(event.id, {
            id: event.id,
            turnId,
            text: "",
            behind: false,
            base: undefined,
            conflicts: new Set(),
            inserts: new Map(),
          });
          stopWatching ??= store.subscribe(change => {
            if (change.origin !== "load") return;
            for (const pending of calls.values()) {
              pending.detached = true;
              pending.inserts.clear();
              pending.base = undefined;
              pending.observed = undefined;
            }
            announce();
          });
        }
        return;
      }
      if (event.type === "tool-input-delta") {
        const call = calls.get(event.id);
        if (call && event.delta) {
          call.text += event.delta;
          call.behind = true;
          flushSoon();
        }
        return;
      }
      if (event.type === "tool-abandoned" || event.type === "tool-result") {
        // A result for a call that is still being followed means the call
        // ran without going through `tools` above. Its preview is not part
        // of what it did.
        const call = calls.get(event.id);
        if (call) {
          abandon(call);
          announce();
        }
      }
    },
    flush,
    settle() {
      cancelScheduled?.();
      cancelScheduled = undefined;
      [...calls.values()].forEach(abandon);
      announce();
    },
    getWriting: () => writing,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
  };
}
