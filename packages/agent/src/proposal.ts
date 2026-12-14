import { proposalSelection, type ProposalAcceptOptions, type ProposalSnapshot } from "@extend-ai/agent-core";
import { formattingSummary, layoutSummary } from "./format";
import { findDocxBlock, indexDocxBlocks } from "./blocks";
import { locateQuote, paragraphText } from "./text";
import { cellBackground, shadingCells } from "./table-shading";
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

export interface DocxProposalAcceptOptions extends DocxApplyOptions, ProposalAcceptOptions {
  /** Defaults to true. Set false only to replay edits without checking the reviewed content. */
  matchReview?: boolean;
}

export interface DocxProposalEdit {
  operation: DocxOp;
  label: string;
  /** Text or location the edit applies to, shown without deletion styling. */
  context?: string;
  before?: string;
  after?: string;
}

export interface DocxProposalSnapshot extends ProposalSnapshot<DocxProposalEdit> {}

// Different sets of cells can have the same display summary and mixed colors.
const shadingReview = new WeakMap<DocxProposalEdit, string>();

export function matchesReview(edit: DocxProposalEdit, reviewed: DocxProposalEdit) {
  return edit.before === reviewed.before && edit.context === reviewed.context &&
    shadingReview.get(edit) === shadingReview.get(reviewed);
}

export function describeEdit(op: DocxOp, model: DocModel): DocxProposalEdit {
  if (op.op === "insertAtOffset") {
    return {
      operation: op,
      label: op.paragraphs
        ? "Insert paragraphs at page boundary"
        : "Insert text at page boundary",
      after: op.text ?? op.paragraphs?.map((p) => p.text).join("\n\n"),
    };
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
      label: op.paragraphs.length === 1 ? "Insert paragraph" : "Insert paragraphs",
      after: op.paragraphs.map((p) => p.text).join("\n\n"),
    };
  }
  if (op.op === "insertTable") {
    return {
      operation: op,
      label: "Insert table",
      after: op.rows.map((row) => row.join(" | ")).join("\n"),
    };
  }
  const index = indexDocxBlocks(model);
  const target = findDocxBlock(index, op.block);
  const node = target?.node;
  const text = node?.type === "paragraph" ? paragraphText(node) : undefined;
  if (op.op === "splitParagraph") {
    const at = locateQuote(text ?? "", op.find, op.occurrence);
    return {
      operation: op,
      label: "Split paragraph",
      before: text,
      after: at.ok ? text?.slice(0, at.start) + "\n\n" + text?.slice(at.start) : undefined,
    };
  }
  if (op.op === "joinParagraphs") {
    const next = findDocxBlock(index, op.next)?.node;
    const second = next?.type === "paragraph" ? paragraphText(next) : "";
    return {
      operation: op,
      label: "Join paragraphs",
      before: [text, second].join("\n\n"),
      after: [text, second].join(op.text ?? ""),
    };
  }
  const properties = (values: object) =>
    Object.entries(values)
      .filter(([, v]) => v !== undefined)
      .map(
        ([name, value]) =>
          name.replace(/[A-Z]/g, (c) => " " + c.toLowerCase()) +
          " " +
          (typeof value === "boolean" ? (value ? "on" : "off") : value)
      )
      .join(" · ");
  if (op.op === "addComment")
    return { operation: op, label: "Add comment", context: op.find ?? text, after: op.text };
  if (op.op === "formatText") {
    const range = op.find ? locateQuote(text ?? "", op.find, op.occurrence) : undefined;
    const styles =
      node?.type === "paragraph"
        ? formattingSummary(
            node,
            range?.ok ? range.start : 0,
            range?.ok ? range.end : Infinity,
            Object.keys(op.style)
          )
        : {};
    return {
      operation: op,
      label: "Format text",
      context: op.find ?? text,
      before: properties(styles) || undefined,
      after: properties(op.style),
    };
  }
  if (op.op === "formatTableCells") {
    if (node?.type !== "table") throw new Error("Missing table for shading review.");
    const cells = shadingCells(node, op.range, message => new Error(message));
    const fills = cells.map(({ row, column }) => cellBackground(node, row, column) ?? "none");
    const first = cells[0]!.cell.nodes[0];
    const sample = first?.type === "paragraph" ? paragraphText(first).trim().slice(0, 64) : "";
    const scope = op.range === "all" ? "Whole table" : op.range.toUpperCase();
    const edit = {
      operation: op,
      label: "Change cell shading",
      context: [scope, cells.length + (cells.length === 1 ? " cell" : " cells"), sample].filter(Boolean).join(" · "),
      before: new Set(fills).size === 1 ? fills[0] : "Mixed",
      after: op.backgroundColor,
    };
    shadingReview.set(edit, JSON.stringify(cells.map(({ cell, row, column }, i) =>
      [row, column, cell.nodes[0]?.blockId, fills[i]]
    )));
    return edit;
  }
  if (op.op === "editTable") {
    const label = {
      insertRow: "Insert row",
      deleteRow: "Delete row",
      insertColumn: "Insert column",
      deleteColumn: "Delete column",
    }[op.action];
    const rows = node?.type === "table" ? node.rows : [];
    const row = op.action.endsWith("Row");
    const cells = row
      ? rows[op.index - 1]?.cells
      : rows.flatMap((r) => r.cells.slice(op.index - 1, op.index));
    const targetText = cells
      ?.map((cell) =>
        cell.nodes.map((p) => (p.type === "paragraph" ? paragraphText(p) : "")).join("\n")
      )
      .join(" | ");
    const context = rows.length + " × " + rows[0]?.cells.length + " table";
    return {
      operation: op,
      label: label + " " + op.index,
      context,
      ...(op.action.startsWith("delete")
        ? { before: targetText }
        : { after: op.values?.join(" | ") || "Empty cells" }),
    };
  }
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
      op.heading !== undefined && (heading ? `Heading ${heading}` : "Body text"),
      op.align !== undefined && (align ?? "Default alignment"),
    ]
      .filter(Boolean)
      .join(" · ");
  const style = node?.type === "paragraph" ? node.style : undefined;
  return {
    operation: op,
    label: "Change paragraph style",
    ...(op.layout ? { context: text } : {}),
    before: [
      format(style?.headingLevel, style?.align),
      op.layout && node?.type === "paragraph" && properties(layoutSummary(model, node)),
    ]
      .filter(Boolean)
      .join(" · "),
    after: [format(op.heading, op.align), op.layout && properties(op.layout)]
      .filter(Boolean)
      .join(" · "),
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
   * Applies the checked edits in one undo step, discarding unchecked edits.
   * An explicit selection overrides the checkboxes. A failed selection keeps
   * the proposal open without changing the document.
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
  const rebase = (updateReview = false): DocxProposalResult => {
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
    // A background read or follow-up must never replace the user's review baseline.
    if (!updateReview) {
      const mismatch = edits.findIndex((edit, i) => !matchesReview(edit, snapshot.edits[i]!));
      if (mismatch >= 0) {
        return {
          ok: false,
          error: {
            index: mismatch,
            code: "invalid_op",
            message: "The document changed. Review or discard the pending edits before continuing.",
          },
        };
      }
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
      const { only, matchReview = true, ...rest } = applyOptions;
      const selection = proposalSelection(snapshot, only);
      if (!selection.ok) {
        return {
          ok: false,
          revision: session.getRevision(),
          error: { ...selection.error, code: "invalid_op" },
        };
      }
      const selected = selection.indices;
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
          (item, i) => !matchesReview(item, snapshot.edits[selected[i]!]!)
        );
        if (mismatch >= 0) {
          const rebased = baseRevision !== revision && rebase(true).ok;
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
