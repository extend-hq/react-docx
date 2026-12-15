import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { indexDocxBlocks, type DocxBlockEntry } from "./blocks";
import { diffDocxBlocks } from "./diff";
import { paragraphText } from "./text";
import type { DocxAgentSession, DocxBlockId } from "./types";

export interface DocxReviewItem {
  block: DocxBlockId;
  /** What the assistant did to the block. */
  change: "changed" | "created" | "removed";
  /** A paragraph's text before the assistant touched it. */
  before?: string;
  /** Its text now. */
  after?: string;
}

/**
 * The assistant's edits that the user has not decided on yet.
 *
 * This is how an editor offers "suggestions" without a second copy of the
 * document: the assistant's edits are applied as they are made, each turn one
 * undo step, and the review keeps track of which blocks they touched and what
 * those blocks looked like before. The app highlights `pending` and gives each
 * block a Keep and a Discard.
 *
 * A block leaves the list when the user keeps or discards it, when it is back
 * to how it was (an undo, or typing the old text back), or when another file
 * is loaded. An edit that is undone and then redone is pending again.
 */
export interface DocxReview {
  /** One entry per block, in the order the assistant first touched them. */
  readonly pending: readonly DocxReviewItem[];
  /**
   * Leaves the assistant's edits to these blocks in place and stops listing
   * them. With no blocks named, all of them.
   */
  keep(blocks?: readonly DocxBlockId[]): void;
  /**
   * Puts these blocks back to how they were before the assistant touched
   * them, as one undo step. Anything the user typed into them since goes too.
   * With no blocks named, all of them. Returns whether the document changed.
   */
  discard(blocks?: readonly DocxBlockId[]): boolean;
  /** Called whenever `pending` changes. */
  subscribe(listener: () => void): () => void;
  /** Stops following the session. */
  close(): void;
}

let discards = 0;

function textOf(entry: DocxBlockEntry | undefined): string | undefined {
  return entry?.node.type === "paragraph"
    ? paragraphText(entry.node)
    : undefined;
}

export function createDocxReview(session: DocxAgentSession): DocxReview {
  // For each block waiting for a decision: the document as it was before the
  // assistant first touched that block. A block the user kept and the
  // assistant then edited again goes back to the kept version, not beyond it.
  const tracked = new Map<DocxBlockId, DocModel>();
  let pending: DocxReviewItem[] = [];
  const listeners = new Set<() => void>();

  const describe = (model: DocModel): DocxReviewItem[] => {
    if (tracked.size === 0) {
      return [];
    }
    const now = indexDocxBlocks(model, "all");
    const bases = new Map<
      DocModel,
      {
        blocks: Map<DocxBlockId, DocxBlockEntry>;
        changed: Set<DocxBlockId>;
        created: Set<DocxBlockId>;
        removed: Set<DocxBlockId>;
      }
    >();
    const items: DocxReviewItem[] = [];
    for (const [block, base] of tracked) {
      let known = bases.get(base);
      if (!known) {
        const diff = diffDocxBlocks(base, model);
        known = {
          blocks: indexDocxBlocks(base, "all").byId,
          changed: new Set(diff.changed),
          created: new Set(diff.created),
          removed: new Set(diff.removed),
        };
        bases.set(base, known);
      }
      const change = known.created.has(block)
        ? "created"
        : known.removed.has(block)
          ? "removed"
          : known.changed.has(block)
            ? "changed"
            : undefined;
      if (!change) {
        continue;
      }
      const before = textOf(known.blocks.get(block));
      const after = textOf(now.byId.get(block));
      items.push({
        block,
        change,
        ...(before === undefined ? {} : { before }),
        ...(after === undefined ? {} : { after }),
      });
    }
    return items;
  };

  /** Stops following blocks that are back to how they were. */
  const forget = (model: DocModel): void => {
    const live = new Set(describe(model).map((item) => item.block));
    for (const block of [...tracked.keys()]) {
      if (!live.has(block)) {
        tracked.delete(block);
      }
    }
  };

  const update = (model: DocModel): void => {
    const next = describe(model);
    const same =
      next.length === pending.length &&
      next.every((item, at) => {
        const other = pending[at]!;
        return (
          item.block === other.block &&
          item.change === other.change &&
          item.before === other.before &&
          item.after === other.after
        );
      });
    pending = next;
    if (same) {
      return;
    }
    for (const listener of [...listeners]) {
      try {
        listener();
      } catch (error) {
        queueMicrotask(() => {
          throw error;
        });
      }
    }
  };

  const stop = session.subscribe((event) => {
    switch (event.origin) {
      case "load":
        tracked.clear();
        break;
      case "agent":
        // A new change empties the redo list, so an edit that had been undone
        // can no longer come back.
        forget(event.previous);
        for (const block of event.touched) {
          if (!tracked.has(block)) {
            tracked.set(block, event.previous);
          }
        }
        forget(event.model);
        break;
      case "user":
        forget(event.model);
        break;
      default:
        // Undo and redo: what is out of the document now may be back later.
        break;
    }
    update(event.model);
  });

  const chosen = (blocks: readonly DocxBlockId[] | undefined): DocxBlockId[] =>
    (blocks ?? [...tracked.keys()]).filter((block) => tracked.has(block));

  return {
    get pending() {
      return pending;
    },

    keep(blocks) {
      for (const block of chosen(blocks)) {
        tracked.delete(block);
      }
      update(session.getModel());
    },

    discard(blocks) {
      const byBase = new Map<DocModel, DocxBlockId[]>();
      for (const block of chosen(blocks)) {
        const base = tracked.get(block)!;
        byBase.set(base, [...(byBase.get(base) ?? []), block]);
      }
      discards += 1;
      const group = `docx-review-discard-${discards}`;
      let changed = false;
      for (const [base, ids] of byBase) {
        changed = session.revert(base, ids, { origin: "user", group }) || changed;
      }
      // Whatever could not be put back, on a document that has since become
      // read-only for instance, stays on the list.
      forget(session.getModel());
      update(session.getModel());
      return changed;
    },

    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },

    close() {
      stop();
      listeners.clear();
    },
  };
}
