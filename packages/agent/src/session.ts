import { createDocxAgentRevisions, type DocxAgentRevisions, type DocxRevisionAuthor } from "./revisions";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { applyDocxOps, applyDocxOpsWithSteps, type DocxApplyOpsOptions, type DocxApplyOpsResult } from "./apply";
import { findDocxBlock, indexDocxBlocks, storyOfBlock } from "./blocks";
import { diffDocxBlocks, revertDocxBlocks } from "./diff";
import { OpFailure } from "./op-core";
import { requiresAcceptance } from "./tracking-policy";
import type {
  DocxDocumentStore,
  DocxStoreChange,
  DocxStoreRange,
} from "./store";
import { locateQuote, occurrencesOf, paragraphText } from "./text";
import type {
  DocxAgentSession,
  DocxAgentView,
  DocxApplyOptions,
  DocxApplyResult,
  DocxBlockId,
  DocxBlockTarget,
  DocxChangeEvent,
  DocxLossPolicy,
  DocxOp,
  DocxViewContext,
} from "./types";

export interface DocxSessionOptions extends DocxLossPolicy {
  /**
   * Record direct edits as Word revisions. Defaults to false.
   * With createDocxAgent, reviewer metadata also applies to pending proposals.
   * Accepting a proposal in the app finalizes it as ordinary content.
   */
  trackChanges?: boolean | DocxRevisionAuthor;
  /** Refuse every edit made through this session, whatever the store allows. */
  readOnly?: boolean;
}

function readOnly(revision: number, reason: string): DocxApplyResult {
  return {
    ok: false,
    revision,
    error: {
      index: 0,
      code: "read_only",
      message: `No edits were applied, because the document cannot be changed: ${reason} Tell the user what you would have changed.`,
    },
  };
}

/** Names a stretch of a paragraph's text the way an edit would. */
function quoteTarget(
  block: DocxBlockId,
  text: string,
  start: number,
  end: number
): DocxBlockTarget {
  if (end <= start) {
    return { block };
  }
  const find = text.slice(start, end);
  const starts = occurrencesOf(text, find);
  const at = starts.indexOf(start);
  return starts.length > 1 && at >= 0
    ? { block, find, occurrence: at + 1 }
    : { block, find };
}

/** Review commands operate on the marked document. Other edits build on the author's working copy. */
function applyTracked(
  model: DocModel,
  ops: DocxOp[],
  options: DocxApplyOpsOptions,
  revisions: DocxAgentRevisions,
  author: DocxRevisionAuthor
): DocxApplyOpsResult {
  if (!Array.isArray(ops)) return applyDocxOps(model, ops, options);
  const batch: Extract<DocxApplyOpsResult, { ok: true }> = {
    ok: true, model, results: [], refused: [], touched: [], rewritten: [], bodyEdits: [],
  };
  let retryIndividuallyUntil = 0;
  for (let start = 0; start < ops.length;) {
    const review = ops[start]?.op === "review";
    let end = start + 1;
    while (start >= retryIndividuallyUntil && end < ops.length && (ops[end]?.op === "review") === review) end++;
    const source = review ? batch.model : revisions.workingCopy(batch.model, author);
    const applied: DocxOp[] = [];
    const outcome = applyDocxOpsWithSteps(source, ops.slice(start, end), options, op => {
      if (!review && requiresAcceptance([op])) {
        throw new OpFailure("unsupported_target",
          `${op.op} cannot be recorded as a Word revision. Propose this edit for approval or ask the user to turn off change tracking.`);
      }
      applied.push(op);
    });
    if (!outcome.ok) return { ok: false, error: { ...outcome.error, index: start + outcome.error.index } };
    if (outcome.model !== source) {
      try {
        batch.model = review ? outcome.model : revisions.record(batch.model, outcome.model, author, applied);
      } catch (error) {
        const message = error instanceof Error ? error.message : "Could not record these edits as Word revisions.";
        if (options.onRefusal === "skip") {
          // A failure to preserve native markup can surface only when the batch is serialized.
          if (end > start + 1) {
            retryIndividuallyUntil = end;
            continue;
          }
          batch.refused.push({
            index: start, code: "unsupported_target",
            message: `${message} Try a smaller change or propose it for approval.`,
          });
          start = end;
          continue;
        }
        return { ok: false, error: {
          index: start + (outcome.results[0]?.index ?? 0), code: "unsupported_target",
          message: `${message} No edits were applied. Try a smaller change or propose it for approval.`,
        } };
      }
    }
    for (const result of outcome.results) batch.results.push({ ...result, index: start + result.index });
    for (const result of outcome.refused) batch.refused.push({ ...result, index: start + result.index });
    for (const id of outcome.touched) batch.touched.push(id);
    for (const id of outcome.rewritten) batch.rewritten.push(id);
    for (const edit of outcome.bodyEdits) batch.bodyEdits.push(edit);
    start = end;
  }
  batch.touched = [...new Set(batch.touched)];
  batch.rewritten = [...new Set(batch.rewritten)];
  return batch;
}

/**
 * The one implementation of `DocxAgentSession`. It turns edit ops into store
 * transactions and store changes into change events, and holds no document
 * state of its own, so any number of sessions can share a store.
 */
export function createDocxSession(
  store: DocxDocumentStore,
  options: DocxSessionOptions = {}
): DocxAgentSession {
  // What an edit made here touched is known exactly, so it is remembered
  // against the model the edit produced. Any other change is compared.
  const revisions = store.agentRevisions ?? createDocxAgentRevisions();
  const author = typeof options.trackChanges === "object" ? options.trackChanges : {};
  const workingCopy = (model: DocModel) => options.trackChanges ? revisions.workingCopy(model, author) : model;
  const ownTouched = new WeakMap<DocModel, DocxBlockId[]>();
  const listeners = new Set<(event: DocxChangeEvent) => void>();
  let stopListening: (() => void) | undefined;

  const onStoreChange = (change: DocxStoreChange): void => {
    let touched =
      change.origin === "agent" || change.origin === "user"
        ? ownTouched.get(change.model)
        : undefined;
    const event: DocxChangeEvent = {
      revision: change.revision,
      origin: change.origin,
      ...(change.label === undefined ? {} : { label: change.label }),
      previous: change.previous,
      model: change.model,
      // Comparing two versions of a long document is real work, and many
      // listeners only want to know that something changed.
      get touched() {
        if (!touched) {
          const diff = diffDocxBlocks(change.previous, change.model);
          touched = [...diff.changed, ...diff.created, ...diff.removed];
        }
        return touched;
      },
    };
    for (const listener of [...listeners]) {
      try {
        listener(event);
      } catch (error) {
        queueMicrotask(() => {
          throw error;
        });
      }
    }
  };

  const reasonNotEditable = (): string | undefined =>
    options.readOnly
      ? "it was opened for reading only."
      : store.getReadOnlyReason();

  /** Turns a block and an optional quote into the offsets the store takes. */
  const toRange = (target: DocxBlockTarget): DocxStoreRange | undefined => {
    const entry = findDocxBlock(indexDocxBlocks(store.getModel(), storyOfBlock(target.block)), target.block);
    if (!entry) {
      return undefined;
    }
    if (target.find === undefined) {
      return { block: entry.id };
    }
    if (entry.node.type !== "paragraph") {
      return undefined;
    }
    const located = locateQuote(
      paragraphText(entry.node),
      target.find,
      target.occurrence
    );
    return located.ok
      ? { block: entry.id, start: located.start, end: located.end }
      : undefined;
  };

  const storeView = store.view;
  const view: DocxAgentView | undefined = storeView && {
    ...(storeView.getPage && { getPage: (page, model) => storeView.getPage!(page, model) }),
    reveal(target) {
      const range = toRange(target);
      return range ? storeView.reveal(range) : false;
    },
    select(target) {
      const range = toRange(target);
      return range ? storeView.select(range) : false;
    },
    getContext(): DocxViewContext {
      const context = storeView.getContext();
      const visibleBlocks = context.visibleBlocks;
      if (!context.selection) {
        return { visibleBlocks };
      }
      const index = indexDocxBlocks(store.getModel());
      const first = findDocxBlock(index, context.selection.start.block);
      const last = findDocxBlock(index, context.selection.end.block);
      if (!first || !last) {
        return { visibleBlocks };
      }
      let from = index.entries.indexOf(first);
      let to = index.entries.indexOf(last);
      let start = context.selection.start.offset;
      let end = context.selection.end.offset;
      if (from > to || (from === to && start > end)) {
        [from, to, start, end] = [to, from, end, start];
      }
      const selection: DocxBlockTarget[] = [];
      for (let at = from; at <= to; at += 1) {
        const entry = index.entries[at]!;
        if (entry.node.type !== "paragraph") {
          continue;
        }
        const text = paragraphText(entry.node);
        const clamp = (offset: number): number =>
          Math.max(0, Math.min(Math.round(offset), text.length));
        selection.push(
          quoteTarget(
            entry.id,
            text,
            at === from ? clamp(start) : 0,
            at === to ? clamp(end) : text.length
          )
        );
      }
      return selection.length > 0
        ? { selection, visibleBlocks }
        : { visibleBlocks };
    },
  };

  return {
    ...(options.allowLoss === undefined ? {} : { allowLoss: options.allowLoss }),
    getModel: () => workingCopy(store.getModel()),
    ...(options.trackChanges ? { getReviewModel: () => store.getModel() } : {}),
    ...(store.getPackage && { getPackage: () => store.getPackage!() }),
    getRevision: () => store.getRevision(),

    apply(ops: DocxOp[], applyOptions: DocxApplyOptions = {}): DocxApplyResult {
      const reason = reasonNotEditable();
      if (reason !== undefined) {
        return readOnly(store.getRevision(), reason);
      }
      const run: { outcome?: DocxApplyOpsResult } = {};
      store.commit(
        (model) => {
          const policy = {
            basePackage: store.getPackage?.(),
            ...(options.allowLoss === undefined
              ? {}
              : { allowLoss: options.allowLoss }),
            ...(applyOptions.onRefusal === undefined
              ? {}
              : { onRefusal: applyOptions.onRefusal }),
          };
          const outcome = options.trackChanges
            ? applyTracked(model, ops, policy, revisions, author)
            : applyDocxOps(model, ops, policy);
          run.outcome = outcome;
          if (!outcome.ok || outcome.model === model) {
            return undefined;
          }
          ownTouched.set(outcome.model, outcome.touched);
          return outcome.model;
        },
        {
          origin: applyOptions.origin ?? "agent",
          ...(applyOptions.label === undefined
            ? {}
            : { label: applyOptions.label }),
          ...(applyOptions.group === undefined
            ? {}
            : { group: applyOptions.group }),
        }
      );
      const revision = store.getRevision();
      const outcome = run.outcome;
      if (!outcome) {
        // The store did not run the edit at all.
        return readOnly(
          revision,
          store.getReadOnlyReason() ?? "it is not accepting changes right now."
        );
      }
      if (!outcome.ok) {
        return { ok: false, revision, error: outcome.error };
      }
      return {
        ok: true,
        revision,
        results: outcome.results,
        refused: outcome.refused,
        touched: outcome.touched,
        rewritten: outcome.rewritten,
      };
    },

    revert(base, blocks, revertOptions = {}): boolean {
      if (reasonNotEditable() !== undefined) {
        return false;
      }
      return store.commit((model) => revisions.revert?.(model, base, blocks) ?? revertDocxBlocks(model, base, blocks), {
        origin: revertOptions.origin ?? "user",
        label: revertOptions.label ?? "Discard edit",
        ...(revertOptions.group === undefined
          ? {}
          : { group: revertOptions.group }),
      });
    },

    undo: () => store.undo(),
    redo: () => store.redo(),

    subscribe(listener: (event: DocxChangeEvent) => void): () => void {
      listeners.add(listener);
      stopListening ??= store.subscribe(onStoreChange);
      return () => {
        listeners.delete(listener);
        if (listeners.size === 0) {
          stopListening?.();
          stopListening = undefined;
        }
      };
    },

    ...(view ? { view } : {}),
  };
}
