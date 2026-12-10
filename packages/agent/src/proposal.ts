import type { DocModel } from "@extend-ai/react-docx-doc-model";
import {
  applyDocxOps,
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
  accept(options?: DocxApplyOptions & { only?: number[] }): DocxApplyResult;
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

  /** Replays the proposal onto the session's document if that has moved on. */
  const rebase = (): DocxProposalResult => {
    const live = session.getModel();
    const outcome = applyDocxOps(live, ops, options);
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
    return {
      ok: true,
      results: outcome.results,
      refused: [],
      touched: outcome.touched,
      rewritten: outcome.rewritten,
    };
  };

  return {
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
      const outcome = applyDocxOps(preview, added, {
        ...options,
        ...(addOptions.onRefusal === undefined
          ? {}
          : { onRefusal: addOptions.onRefusal }),
      });
      if (!outcome.ok) {
        return { ok: false, error: outcome.error };
      }
      // Only what was taken up is recorded. New blocks keep the ids the
      // preview gave them when the ops are replayed, so later ops that name
      // those blocks still find them.
      ops = [...ops, ...pinDocxOps(added, outcome.results)];
      preview = outcome.model;
      touched = [...new Set([...touched, ...outcome.touched])];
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

    accept(
      applyOptions: DocxApplyOptions & { only?: number[] } = {}
    ): DocxApplyResult {
      if (status !== "open") {
        return { ok: false, revision: session.getRevision(), error: closed() };
      }
      const { only, ...rest } = applyOptions;
      const kept = only ? ops.filter((_, at) => only.includes(at)) : ops;
      const result = session.apply(kept, rest);
      if (result.ok) {
        status = "accepted";
        preview = session.getModel();
      }
      return result;
    },

    discard(): void {
      if (status === "open") {
        status = "discarded";
      }
    },
  };
}
