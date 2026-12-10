import {
  revertDocxBlocks,
  runDocxEdit,
  type AgentTool,
  type AgentToolCallContext,
  type AgentToolResult,
  type DocxAgentSession,
  type DocxBlockId,
  type DocxDocumentStore,
  type DocxOp,
} from "@extend-ai/react-docx-agent";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import {
  completeNumber,
  completeString,
  partialField,
  readPartialJson,
  type PartialJson,
} from "./partial-json";
import type { AgentTurnEvent } from "./types";

/**
 * Shows what the assistant is adding to the document while it is still
 * writing it.
 *
 * A model sends an edit as one tool call, and the call only runs once all of
 * its input has arrived. For three new paragraphs that is many seconds in
 * which nothing happens, and then all of it appears at once. This follows the
 * call's input as it streams and puts new paragraphs into the document as
 * their text arrives, growing a few words at a time.
 *
 * What is shown is a preview, and the edit tool stays the one thing that
 * decides what an edit does. When the call runs, the tool's own code works
 * the edit out for real on the document as it would be without the preview,
 * and the document goes from the preview to that result in one step. So the
 * outcome, and what the model is told about it, are exactly what they would
 * have been with no preview:
 * the preview can be incomplete, or even wrong, and nothing follows from it.
 * A call that never runs has its preview taken back.
 *
 * Only added paragraphs are shown early. Replacing or deleting text is not
 * something to do on half an instruction.
 */
export interface LiveEditsOptions {
  store: DocxDocumentStore;
  session: DocxAgentSession;
  /** The tools `createDocxTools` made, with edits applied directly. */
  tools: readonly AgentTool[];
  /** Runs `run` after `delayMs`. Returns a way to call that off. */
  schedule?: (run: () => void, delayMs: number) => () => void;
  now?: () => number;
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
  handle(event: AgentTurnEvent, turnId: string): void;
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
const ALIGNMENTS = new Set(["left", "center", "right", "justify"]);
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
  heading: number | undefined;
  align: string | undefined;
}

interface ShownInsert {
  anchorKey: string;
  anchor: Anchor;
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
  heading: number | undefined;
  align: string | undefined;
}

function paragraphSoFar(item: PartialJson): ParagraphSoFar | undefined {
  const text = partialField(item, "text");
  if (text?.type !== "string") {
    return undefined;
  }
  const heading = completeNumber(partialField(item, "heading"));
  const align = completeString(partialField(item, "align"));
  return {
    text: text.value,
    whole: text.complete,
    // 0 is how the edit tool spells "body text".
    heading:
      heading !== undefined &&
      Number.isInteger(heading) &&
      heading >= 1 &&
      heading <= 9
        ? heading
        : undefined,
    align: align !== undefined && ALIGNMENTS.has(align) ? align : undefined,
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
  let cancelScheduled: (() => void) | undefined;
  let lastShownAt = Number.NEGATIVE_INFINITY;
  let lastCostMs = 0;

  const shownIds = (call: FollowedCall): DocxBlockId[] =>
    [...call.inserts.values()].flatMap((insert) =>
      insert.blocks.map((block) => block.id)
    );

  const announce = (): void => {
    const next = [...calls.values()]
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

  /**
   * Makes one change for the preview. Returns the blocks it added, or nothing
   * when the document refused the change.
   */
  const change = (
    call: FollowedCall,
    op: Record<string, unknown>
  ): DocxBlockId[] | undefined => {
    call.base ??= session.getModel();
    const result = session.apply([op as unknown as DocxOp], applyOptions(call));
    return result.ok ? (result.results[0]?.created ?? []) : undefined;
  };

  const takeBack = (call: FollowedCall, ids: readonly DocxBlockId[]): void => {
    if (ids.length > 0 && call.base) {
      session.revert(call.base, [...ids], applyOptions(call));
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
      insert = { anchorKey: key, anchor, blocks: [], broken: false };
      call.inserts.set(index, insert);
    }
    if (insert.broken) {
      return;
    }

    for (let at = 0; at < items.length; at += 1) {
      const paragraph = paragraphSoFar(items[at]!);
      if (!paragraph) {
        break;
      }
      const shown = insert.blocks[at];
      if (!shown) {
        if (paragraph.text === "" && !paragraph.whole) {
          // Its text has not begun. An empty paragraph is added only once it
          // is known to be meant as one.
          break;
        }
        const previous = insert.blocks[at - 1];
        const created = change(call, {
          op: "insertParagraphs",
          ...(previous
            ? { after: previous.id }
            : "end" in insert.anchor
              ? {}
              : insert.anchor),
          paragraphs: [
            {
              text: paragraph.text,
              ...(paragraph.heading === undefined
                ? {}
                : { heading: paragraph.heading }),
              ...(paragraph.align === undefined ? {} : { align: paragraph.align }),
            },
          ],
        });
        const id = created?.[0];
        if (id === undefined) {
          insert.broken = true;
          break;
        }
        insert.blocks.push({
          id,
          text: paragraph.text,
          heading: paragraph.heading,
          align: paragraph.align,
        });
        continue;
      }

      if (shown.text !== paragraph.text) {
        if (!change(call, { op: "setText", block: shown.id, text: paragraph.text })) {
          insert.broken = true;
          break;
        }
        shown.text = paragraph.text;
      }
      if (shown.heading !== paragraph.heading || shown.align !== paragraph.align) {
        const restyled = change(call, {
          op: "setParagraphStyle",
          block: shown.id,
          ...(shown.heading === paragraph.heading
            ? {}
            : { heading: paragraph.heading ?? null }),
          ...(shown.align === paragraph.align
            ? {}
            : { align: paragraph.align ?? null }),
        });
        if (!restyled) {
          insert.broken = true;
          break;
        }
        shown.heading = paragraph.heading;
        shown.align = paragraph.align;
      }
    }
  };

  /** Brings what is showing up to `input`, as far as `input` goes. */
  const show = (call: FollowedCall, input: PartialJson | undefined): void => {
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
    // Everything the call adds is put on show first, so that each paragraph
    // already has the id it will keep.
    try {
      show(call, readPartialJson(JSON.stringify(input) ?? ""));
    } catch {
      // Input that cannot be written back out as JSON is for the tool to refuse.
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
    store.commit(() => made, applyOptions(call));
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
        if (event.name === EDIT_TOOL) {
          calls.set(event.id, {
            id: event.id,
            turnId,
            text: "",
            behind: false,
            base: undefined,
            inserts: new Map(),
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
