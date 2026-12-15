import type { AgentToolStreamEvent } from "@extend-ai/agent-core";
import { diffDocxBlocks, revertDocxBlocks } from "./diff";
import { applyDocxOps } from "./apply";
import { findDocxBlock, indexDocxBlocks, storyOfBlock } from "./blocks";
import { locateQuote, paragraphText } from "./text";
import { changedSpan, countWords, revealWords, streamingTextPrefix, type WordFrame } from "./stream-words";
import { runDocxEdit, type DocxToolsOptions } from "./tools";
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
export { streamingTextPrefix } from "./stream-words";

export type DocxToolStreamEvent = AgentToolStreamEvent;

export interface DocxStreamText {
  block: DocxBlockId;
  /** Start of the new text in UTF-16 code units. */
  start: number;
  text: string;
}

export interface LiveEditsOptions extends Pick<DocxToolsOptions, "operations" | "commentAuthor" | "commentDate" | "imageAssets"> {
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
  /** The blocks receiving text from this call. */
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
const MIN_INTERVAL_MS = 28;
const MAX_INTERVAL_MS = 96;
const INTERVAL_PER_COST = 3;
const CATCH_UP_MS = 420;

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
  input?: PartialJson;
  wordsPerFrame: number;
  finishBy?: number;
  drained?: () => void;
  execution?: Promise<AgentToolResult>;
  abandoned?: boolean;
  /** The document as it was before anything of this call was shown. */
  base: DocModel | undefined;
  observed?: DocModel;
  conflicts: Set<DocxBlockId>;
  detached?: boolean;
  /** By the op's place in the call's list of edits. */
  inserts: Map<number, ShownInsert>;
  changes: Map<number, ShownText>;
}

interface ShownText {
  block: DocxBlockId;
  text: string;
  source?: DocModel;
  last?: DocModel;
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

function textSoFar(value: PartialJson | undefined, shown: number): string | undefined {
  if (value?.type !== "string") return undefined;
  const text = value.value.replace(/\r\n?/g, "\n");
  return value.complete ? text : streamingTextPrefix(text, shown);
}

function paragraphSoFar(item: PartialJson, shown: number): ParagraphSoFar | undefined {
  const text = partialField(item, "text");
  if (text?.type !== "string") {
    return undefined;
  }
  const heading = completeNumber(partialField(item, "heading"));
  const align = completeString(partialField(item, "align"));
  return {
    text: textSoFar(text, shown)!,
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
  let anonymousId = 0;

  const shownIds = (call: FollowedCall): DocxBlockId[] =>
    [...new Set([
      ...[...call.inserts.values()].flatMap(insert => insert.blocks.map(block => block.id)),
      ...[...call.changes.values()].map(change => change.block),
    ])];

  const notifyText = (addition: DocxStreamText): void => {
    try {
      options.onText?.(addition);
    } catch (error) {
      queueMicrotask(() => { throw error; });
    }
  };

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
    if (call.base && call.observed && call.observed !== current) {
      const diff = diffDocxBlocks(call.observed, current);
      const touched = new Set([...diff.changed, ...diff.removed]);
      const ids = shownIds(call);
      for (const id of ids) {
        if (touched.has(id)) call.conflicts.add(id);
      }
      let safe = ids.filter(id => !call.conflicts.has(id));
      let base = revertDocxBlocks(current, call.base, safe);
      // A cell may require restoring its entire table. Keep concurrent edits
      // in that table if the preview can no longer be taken out on its own.
      if (call.changes.size && base !== current) {
        const removed = diffDocxBlocks(current, base);
        const index = indexDocxBlocks(current, safe.some(storyOfBlock) ? "all" : "body");
        const owner = (id: DocxBlockId) => {
          const entry = index.byId.get(id);
          return entry && (entry.story?.nodes ?? current.nodes)[entry.bodyIndex];
        };
        const affectedTables = new Set([...removed.changed, ...removed.created, ...removed.removed]
          .filter(id => !safe.includes(id)).map(owner));
        for (const id of safe) {
          const entry = index.byId.get(id);
          if (entry?.depth && affectedTables.has(owner(id))) call.conflicts.add(id);
        }
        if (call.conflicts.size) {
          safe = ids.filter(id => !call.conflicts.has(id));
          base = revertDocxBlocks(current, call.base, safe);
        }
      }
      call.base = base;
    }
    call.observed = current;
  };

  const takeBack = (call: FollowedCall, ids: readonly DocxBlockId[]): void => {
    if (!call.detached && ids.length && call.base) {
      checkPreview(call);
      if (ids.length === shownIds(call).length) {
        store.commit(() => call.base, applyOptions(call));
      } else {
        session.revert(call.base, ids.filter(id => !call.conflicts.has(id)), applyOptions(call));
      }
      call.observed = store.getModel();
    }
  };

  const showInsert = (
    call: FollowedCall,
    index: number,
    anchor: Anchor,
    items: readonly PartialJson[],
    frame: WordFrame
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
    for (let at = 0; at < items.length && !frame.pending; at += 1) {
      const shown = insert.blocks[at];
      const paragraph = paragraphSoFar(items[at]!, shown?.text.length ?? 0);
      if (!paragraph || (!paragraph.text && !paragraph.whole)) break;
      paragraph.text = revealWords(paragraph.text, shown?.text.length ?? 0, frame);
      if (!shown && !paragraph.text && frame.pending) break;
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
    if (call.abandoned) takeBack(call, shownIds(call));
    else if (!call.detached) additions.forEach(notifyText);
  };

  const showChange = (call: FollowedCall, index: number, op: PartialJson, kind: "setText" | "replaceText", frame: WordFrame): void => {
    const ref = completeString(partialField(op, "block"));
    const shown = call.changes.get(index);
    const field = partialField(op, kind === "setText" ? "text" : "replace");
    const target = textSoFar(field, shown?.text.length ?? 0);
    if (!ref || target === undefined || target === shown?.text || (shown && !shown.source)) return;
    const current = session.getModel();
    // Reapply the quote against its original runs so every intermediate
    // version uses the same formatting and match as the complete edit.
    const source = !shown?.source ? current : current === shown.last ? shown.source
      : revertDocxBlocks(current, shown.source, [shown.block]);
    const entry = findDocxBlock(indexDocxBlocks(source, storyOfBlock(ref)), ref);
    if (entry?.node.type !== "paragraph") return;
    let start = 0;
    let original = paragraphText(entry.node);
    let following = "";
    const find = completeString(partialField(op, "find"))?.replace(/\r\n?/g, "\n");
    const occurrence = completeNumber(partialField(op, "occurrence"));
    if (kind === "replaceText") {
      if (!find) return;
      const range = locateQuote(original, find, occurrence);
      if (!range.ok) return;
      start = range.start;
      following = original.charAt(range.end);
      original = original.slice(start, range.end);
    }
    const span = changedSpan(original, target, !!field?.complete);
    const from = shown?.text.length ?? span.start;
    const end = Math.max(from, span.end);
    if (!shown && (original === target || (!field?.complete && end === from))) return;
    const suffix = target.slice(end);
    let visible = revealWords(target.slice(0, end), from, frame);
    if (frame.pending || !field?.complete) {
      if (suffix || following) visible = visible.replace(/ +$/u, "");
      if (visible.length <= from) return;
    }
    const text = visible + suffix;
    const edit: DocxOp = kind === "replaceText"
      ? { op: kind, block: entry.id, find: find!, replace: text, ...(occurrence === undefined ? {} : { occurrence }) }
      : { op: kind, block: entry.id, text };
    if (!shown) {
      if (!session.apply([edit], applyOptions(call)).ok) {
        frame.pending = false;
        return;
      }
    } else {
      const outcome = applyDocxOps(source, [edit], { allowLoss: session.allowLoss, basePackage: store.getPackage?.() });
      if (!outcome.ok || !store.commit(() => outcome.model, applyOptions(call))) {
        frame.pending = false;
        return;
      }
    }
    call.base ??= current;
    call.observed = store.getModel();
    call.changes.set(index, field?.complete && visible.length === end
      ? { block: entry.id, text: target }
      : { block: entry.id, text: visible, source, last: call.observed });
    if (call.abandoned) takeBack(call, shownIds(call));
    else if (!call.detached && visible.length > from) {
      notifyText({ block: entry.id, start: start + from, text: visible.slice(from) });
    }
  };

  const pendingWordCount = (call: FollowedCall, ops: readonly PartialJson[]): number => {
    let count = 0;
    for (const [index, op] of ops.entries()) {
      const kind = completeString(partialField(op, "op"));
      const paragraphs = partialField(op, "paragraphs");
      if (kind === "insertParagraphs" && paragraphs?.type === "array") {
        const blocks = call.inserts.get(index)?.blocks;
        for (const [at, paragraph] of paragraphs.items.entries()) {
          const text = partialField(paragraph, "text");
          if (text?.type === "string") count += countWords(text.value.slice(blocks?.[at]?.text.length ?? 0));
        }
      } else if (kind === "replaceText" || kind === "setText") {
        const text = partialField(op, kind === "setText" ? "text" : "replace");
        const shown = call.changes.get(index);
        if (text?.type !== "string" || text.value === shown?.text) continue;
        let original = completeString(partialField(op, "find")) ?? "";
        if (kind === "setText") {
          const ref = completeString(partialField(op, "block"));
          const entry = ref && findDocxBlock(indexDocxBlocks(shown?.source ?? session.getModel(), storyOfBlock(ref)), ref);
          if (entry && entry.node.type === "paragraph") original = paragraphText(entry.node);
        }
        const span = changedSpan(original, text.value, text.complete);
        count += countWords(text.value.slice(shown?.text.length ?? span.start, span.end));
      }
    }
    return count;
  };

  const frameInterval = () =>
    Math.min(MAX_INTERVAL_MS, Math.max(MIN_INTERVAL_MS, lastCostMs * INTERVAL_PER_COST));

  const show = (call: FollowedCall, immediate: boolean): boolean => {
    checkPreview(call);
    if (call.conflicts.size || call.detached || call.abandoned) return false;
    const fresh = !call.input;
    call.input ??= readPartialJson(call.text);
    const ops = partialField(call.input, "ops");
    if (ops?.type !== "array") return false;
    if (fresh && !immediate) {
      const frames = Math.floor(CATCH_UP_MS / frameInterval());
      call.wordsPerFrame = Math.max(1, Math.ceil(pendingWordCount(call, ops.items) / frames));
    }
    const frame: WordFrame = { words: immediate ? Infinity : call.wordsPerFrame, pending: false };
    for (const [index, op] of ops.items.entries()) {
      const kind = completeString(partialField(op, "op"));
      if (options.operations && !options.operations.some(name => name === kind)) continue;
      if (kind === "insertParagraphs") {
        const paragraphs = partialField(op, "paragraphs");
        const anchor = anchorOf(op);
        if (paragraphs?.type === "array" && anchor) showInsert(call, index, anchor, paragraphs.items, frame);
      } else if (kind === "replaceText" || kind === "setText") {
        showChange(call, index, op, kind, frame);
      }
      if (frame.pending || call.abandoned || call.detached) break;
    }
    return frame.pending && !call.abandoned && !call.detached;
  };

  const flush = (immediate = true): void => {
    cancelScheduled?.();
    cancelScheduled = undefined;
    const started = now();
    let shown = false;
    for (const call of [...calls.values()]) {
      if (!call.behind) {
        continue;
      }
      call.behind = show(call, immediate || (call.finishBy !== undefined && started >= call.finishBy));
      if (!call.behind) call.drained?.();
      shown = true;
    }
    if (shown) {
      lastShownAt = now();
      lastCostMs = lastShownAt - started;
      announce();
    }
    if ([...calls.values()].some(call => call.behind)) flushSoon();
  };

  const flushSoon = (): void => {
    if (cancelScheduled) {
      return;
    }
    const wait = Math.max(0, lastShownAt + frameInterval() - now());
    cancelScheduled = schedule(() => {
      cancelScheduled = undefined;
      flush(false);
    }, wait);
  };

  const abandon = (call: FollowedCall): void => {
    call.abandoned = true;
    calls.delete(call.id);
    takeBack(call, shownIds(call));
    call.drained?.();
  };

  const follow = (id: string, turnId: string): FollowedCall => {
    const call: FollowedCall = {
      id, turnId, text: "", behind: false, wordsPerFrame: 1, base: undefined,
      conflicts: new Set(), inserts: new Map(), changes: new Map(),
    };
    calls.set(id, call);
    stopWatching ??= store.subscribe(change => {
      if (change.origin !== "load") return;
      for (const pending of calls.values()) {
        pending.detached = true;
        pending.inserts.clear();
        pending.changes.clear();
        pending.base = undefined;
        pending.observed = undefined;
        pending.drained?.();
      }
      announce();
    });
    return call;
  };

  const receiveInput = (call: FollowedCall, input: unknown): void => {
    let json: string | undefined;
    try {
      json = JSON.stringify(input);
    } catch {
      // The edit tool validates inputs that cannot be represented as JSON.
    }
    if (json && json !== call.text) {
      call.text = json;
      call.input = undefined;
      call.behind = true;
    }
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
    receiveInput(call, input);
    if (call.behind && !call.detached) {
      call.finishBy = now() + CATCH_UP_MS;
      await new Promise<void>(resolve => {
        call.drained = resolve;
        flushSoon();
      });
    }
    if (call.abandoned) return errorResult("The tool call was abandoned.");
    checkPreview(call);
    if (call.detached) return errorResult("A different document is open. Read it before editing.");
    if (call.conflicts.size) {
      takeBack(call, shownIds(call));
      return errorResult("The preview was edited while this call was streaming. Read the document before retrying.");
    }
    const ids = shownIds(call);
    const base = call.base;
    if (ids.length === 0 || !base) {
      return tool.execute(input, context);
    }

    // The edit is worked out on the side, on the document as it would be
    // without the preview, by the code the edit tool itself runs.
    const { model: made, result } = runDocxEdit(
      base,
      pinned(call, input),
      {
        allowLoss: session.allowLoss, basePackage: store.getPackage?.(), operations: options.operations,
        commentAuthor: options.commentAuthor, commentDate: options.commentDate, imageAssets: options.imageAssets,
      }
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
        if (id === undefined) {
          const unclaimed = [...calls.values()].filter(pending => !pending.execution);
          if (unclaimed.length === 1) call = unclaimed[0];
          else if (unclaimed.length > 1) {
            unclaimed.forEach(abandon);
            announce();
          }
        }
        if (!call) {
          let callId = id;
          while (callId === undefined || calls.has(callId)) callId = `local-${++anonymousId}`;
          call = follow(callId, context?.turnId ?? callId);
        }
        if (call.execution) return call.execution;
        try {
          call.execution = run(tool, call, input, context);
          return await call.execution;
        } catch (error) {
          takeBack(call, shownIds(call));
          throw error;
        } finally {
          if (calls.get(call.id) === call) calls.delete(call.id);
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
          follow(event.id, turnId);
        }
        return;
      }
      if (event.type === "tool-input-delta") {
        const call = calls.get(event.id);
        if (call && event.delta) {
          call.text += event.delta;
          call.input = undefined;
          call.behind = true;
          flushSoon();
        }
        return;
      }
      if (event.type === "tool-input") {
        const call = calls.get(event.id);
        if (call && !call.detached) {
          receiveInput(call, event.input);
          if (call.behind) flushSoon();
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
