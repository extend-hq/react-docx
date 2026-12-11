import { findDocxBlock, indexDocxBlocks } from "./blocks";
import { paragraphText } from "./text";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import {
  applyDocxOpsWithSteps,
  pinDocxOps,
  type DocxApplyOpsOptions,
} from "./apply";
import type {
  DocxAgentSession,
  DocxApplyOptions,
  DocxApplyResult,
  DocxBlockId,
  DocxOp,
  DocxOpError,
  DocxOpResult,
  DocxRefusalMode,
} from "./types";

export type DocxProposalResult =
  | {
      ok: true;
      /** One entry per edit that was taken up, in order. */
      results: DocxOpResult[];
      /** Edits left out under `onRefusal: "skip"`. Otherwise empty. */
      refused: DocxOpError[];
      touched: DocxBlockId[];
      rewritten: DocxBlockId[];
    }
  | { ok: false; error: DocxOpError };

export interface DocxProposalAcceptOptions extends DocxApplyOptions {
  only?: readonly number[];
  /** Verify the reviewed text and formatting when applying a selection or rebasing. */
  matchReview?: boolean;
}

export interface DocxProposalEdit {
  operation: DocxOp;
  label: string;
  before?: string;
  after?: string;
}

export interface DocxProposalSnapshot {
  status: DocxProposal["status"];
  edits: readonly DocxProposalEdit[];
  selected: readonly number[];
  acceptedIndices: readonly number[];
}

export function describeEdit(op: DocxOp, model: DocModel): DocxProposalEdit {
  if (op.op === "insertAtOffset") {
    return { operation: op, label: op.paragraphs ? "Insert paragraphs at page boundary" : "Insert text at page boundary",
      after: op.text ?? op.paragraphs?.map(p => p.text).join("\n\n") };
  }
  if (op.op === "replaceText") {
    return {
      operation: op,
      label: "Replace text",
      before: op.find,
      after: op.replace,
    };
  }
  if (op.op === "insertParagraphs") {
    return {
      operation: op,
      label:
        op.paragraphs.length === 1 ? "Insert paragraph" : "Insert paragraphs",
      after: op.paragraphs.map((p) => p.text).join("\n\n"),
    };
  }
  const index = indexDocxBlocks(model);
  const target = findDocxBlock(index, op.block);
  const node = target?.node;
  const text = node?.type === "paragraph" ? paragraphText(node) : undefined;
  if (op.op === "deleteBlock") {
    if (node?.type === "table") {
      const contents = index.entries.flatMap((entry) =>
        entry.bodyIndex === target?.bodyIndex && entry.node.type === "paragraph"
          ? [paragraphText(entry.node)]
          : []
      );
      return {
        operation: op,
        label: "Delete table",
        before: contents.join("\n"),
      };
    }
    return { operation: op, label: "Delete paragraph", before: text };
  }
  if (op.op === "setText") {
    return {
      operation: op,
      label: "Rewrite paragraph",
      before: text,
      after: op.text,
    };
  }
  const format = (heading?: number | null, align?: string | null) =>
    [
      op.heading !== undefined &&
        (heading ? `Heading ${heading}` : "Body text"),
      op.align !== undefined && (align ?? "Default alignment"),
    ]
      .filter(Boolean)
      .join(" · ");
  const style = node?.type === "paragraph" ? node.style : undefined;
  return {
    operation: op,
    label: "Change paragraph style",
    before: format(style?.headingLevel, style?.align),
    after: format(op.heading, op.align),
  };
}

/**
 * Edits that wait for someone to say yes. A proposal is the same ops an
 * immediate edit would use, run against a copy: the document itself does not
 * change until `accept`.
 *
 * Accepting replays the ops against the document as it is at that moment.
 * Because text is named by quoting it, edits the user made elsewhere in the
 * meantime are kept, and an edit whose quoted text has since changed fails
 * cleanly, with nothing applied, instead of landing in the wrong place.
 */
export interface DocxProposal {
  readonly status: "open" | "accepted" | "discarded";
  getSnapshot(): DocxProposalSnapshot;
  setSelected(index: number, selected: boolean): void;
  subscribe(listener: () => void): () => void;
  /** Every edit proposed so far, in a form that can be stored and replayed. */
  readonly ops: readonly DocxOp[];
  /** The document as it would be with the edits applied. */
  readonly preview: DocModel;
  /** Blocks the edits change, create or remove. */
  readonly touched: readonly DocxBlockId[];
  /**
   * Adds edits on top of those already proposed. All of them or none, unless
   * `onRefusal` is "skip": then an edit that cannot be made is left out of
   * the proposal and listed in the result.
   */
  add(
    ops: readonly unknown[],
    options?: { onRefusal?: DocxRefusalMode }
  ): DocxProposalResult;
  /** Brings the preview up to date after the document changed underneath. */
  refresh(): DocxProposalResult;
  /**
   * Applies the proposed edits as one undo step and closes the proposal. With
   * `only`, just the edits at those positions in `ops` are applied and the
   * rest are dropped; that fails, applying nothing, if a kept edit depends on
   * a dropped one, such as an edit to a block a dropped edit would have added.
   */
  accept(options?: DocxProposalAcceptOptions): DocxApplyResult;
  discard(): void;
}

function closed(): DocxOpError {
  return {
    index: 0,
    code: "invalid_op",
    message: "These proposed edits have already been accepted or discarded.",
  };
}

/**
 * Works with any session. The preview is built under the session's own rules
 * about what an edit may drop, so what it shows is what accepting would do.
 */
export function createDocxProposal(session: DocxAgentSession): DocxProposal {
  const options: DocxApplyOpsOptions =
    session.allowLoss === undefined ? {} : { allowLoss: session.allowLoss };
  let status: DocxProposal["status"] = "open";
  let ops: DocxOp[] = [];
  let baseRevision = session.getRevision();
  let preview = session.getModel();
  let touched: DocxBlockId[] = [];

  const listeners = new Set<() => void>();
  const excluded = new Set<number>();
  let snapshot: DocxProposalSnapshot = {
    status,
    edits: [],
    selected: [],
    acceptedIndices: [],
  };
  const publish = (
    edits: readonly DocxProposalEdit[],
    acceptedIndices: readonly number[] = []
  ) => {
    const selected = edits.map((_, i) => i).filter((i) => !excluded.has(i));
    snapshot = { status, edits, selected, acceptedIndices };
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

  /** Replays the proposal onto the session's document if that has moved on. */
  const rebase = (): DocxProposalResult => {
    const live = session.getModel();
    const edits: DocxProposalEdit[] = [];
    const outcome = applyDocxOpsWithSteps(live, ops, options, (op, before) =>
      edits.push(describeEdit(op, before))
    );
    if (!outcome.ok) {
      return {
        ok: false,
        error: {
          ...outcome.error,
          message: `The document was changed after these edits were proposed, and they no longer fit it. ${outcome.error.message}`,
        },
      };
    }
    baseRevision = session.getRevision();
    preview = outcome.model;
    touched = outcome.touched;
    publish(edits);
    return {
      ok: true,
      results: outcome.results,
      refused: [],
      touched: outcome.touched,
      rewritten: outcome.rewritten,
    };
  };

  return {
    getSnapshot: () => snapshot,
    setSelected(index, selected) {
      if (
        status !== "open" ||
        !Number.isInteger(index) ||
        !snapshot.edits[index]
      )
        return;
      if (selected === !excluded.has(index)) return;
      if (selected) excluded.delete(index);
      else excluded.add(index);
      publish(snapshot.edits);
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    get status() {
      return status;
    },
    get ops() {
      return ops;
    },
    get preview() {
      return preview;
    },
    get touched() {
      return touched;
    },

    add(
      added: readonly unknown[],
      addOptions: { onRefusal?: DocxRefusalMode } = {}
    ): DocxProposalResult {
      if (status !== "open") {
        return { ok: false, error: closed() };
      }
      if (session.getRevision() !== baseRevision) {
        const rebased = rebase();
        if (!rebased.ok) {
          return rebased;
        }
      }
      const edits: DocxProposalEdit[] = [];
      const outcome = applyDocxOpsWithSteps(
        preview,
        added,
        {
          ...options,
          ...(addOptions.onRefusal === undefined
            ? {}
            : { onRefusal: addOptions.onRefusal }),
        },
        (op, before) => edits.push(describeEdit(op, before))
      );
      if (!outcome.ok) {
        return { ok: false, error: outcome.error };
      }
      // Only what was taken up is recorded. New blocks keep the ids the
      // preview gave them when the ops are replayed, so later ops that name
      // those blocks still find them.
      ops = [...ops, ...pinDocxOps(added, outcome.results)];
      preview = outcome.model;
      touched = [...new Set([...touched, ...outcome.touched])];
      publish([...snapshot.edits, ...edits]);
      return {
        ok: true,
        results: outcome.results,
        refused: outcome.refused,
        touched: outcome.touched,
        rewritten: outcome.rewritten,
      };
    },

    refresh(): DocxProposalResult {
      if (status !== "open") {
        return { ok: false, error: closed() };
      }
      return rebase();
    },

    accept(applyOptions: DocxProposalAcceptOptions = {}): DocxApplyResult {
      if (status !== "open") {
        return { ok: false, revision: session.getRevision(), error: closed() };
      }
      const { only, matchReview, ...rest } = applyOptions;
      const included = only && new Set(only);
      const selected = ops
        .map((_, i) => i)
        .filter((i) => !included || included.has(i));
      const kept = selected.map((i) => ops[i]!);
      if (
        matchReview &&
        (baseRevision !== session.getRevision() || kept.length !== ops.length)
      ) {
        const actual: DocxProposalEdit[] = [];
        const checked = applyDocxOpsWithSteps(
          session.getModel(),
          kept,
          options,
          (op, before) => actual.push(describeEdit(op, before))
        );
        const revision = session.getRevision();
        if (!checked.ok) return { ok: false, revision, error: checked.error };
        const mismatch = actual.findIndex(
          (item, i) => item.before !== snapshot.edits[selected[i]!]!.before
        );
        if (mismatch >= 0) {
          const rebased = baseRevision !== revision && rebase().ok;
          return {
            ok: false,
            revision,
            error: {
              index: selected[mismatch]!,
              code: "invalid_op",
              message: rebased
                ? "The document changed. Review the updated edits before accepting."
                : "This selection depends on another edit. Include the earlier change or reject the proposal.",
            },
          };
        }
      }
      const result = session.apply(kept, rest);
      if (result.ok) {
        status = "accepted";
        preview = session.getModel();
        publish(
          snapshot.edits,
          result.results.map((r) => selected[r.index]!)
        );
      }
      return result;
    },

    discard(): void {
      if (status === "open") {
        status = "discarded";
        publish(snapshot.edits);
      }
    },
  };
}
