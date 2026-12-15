import { createDocxAgentRevisions, type DocxAgentRevisions } from "./revisions";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import {
  ensureDocModelBlockIds,
  type DocModel,
} from "@extend-ai/react-docx-doc-model";
import type { DocxBlockId, DocxChangeOrigin } from "./types";

/**
 * The seam between a document and what drives it. A store holds the current
 * model, its undo history and its listeners, and knows nothing about edit
 * operations: it is handed a function from one model to the next. The session
 * in this package is written once against this interface, and runs unchanged
 * over the in-memory store below or over the store an open editor provides.
 */
export interface DocxDocumentStore {
  readonly agentRevisions?: DocxAgentRevisions;
  getPackage?(): OoxmlPackage | undefined;
  getModel(): DocModel;
  /** Increases by one with every change to the model, whoever made it. */
  getRevision(): number;
  /** Why the document cannot be edited, when it cannot. */
  getReadOnlyReason(): string | undefined;
  /**
   * Changes the document in one transaction. `update` is called at most once,
   * synchronously, with the current model, and must not call the store.
   *
   * When it returns a different model, that becomes the document, the revision
   * goes up by one, and one undo step is recorded: a new one, or the newest
   * existing one when `group` matches it and nothing else has changed the
   * document in between. When it returns `undefined` or the model it was
   * given, nothing happens. A read-only store does not call it.
   *
   * Returns whether the document changed.
   */
  commit(
    update: (model: DocModel) => DocModel | undefined,
    options?: DocxStoreCommitOptions
  ): boolean;
  undo(): boolean;
  redo(): boolean;
  /**
   * Listeners hear about every change after it is complete, in order. They may
   * be told during the call that made the change or shortly after it.
   */
  subscribe(listener: (change: DocxStoreChange) => void): () => void;
  /** The document as a .docx file, where the store can produce one. */
  getDocxBytes?(): Promise<ArrayBuffer>;
  /** What only an attached viewer can do. */
  view?: DocxStoreView;
}

export interface DocxStoreCommitOptions {
  origin?: Extract<DocxChangeOrigin, "agent" | "user">;
  label?: string;
  group?: string;
}

export interface DocxStoreChange {
  revision: number;
  origin: DocxChangeOrigin;
  label?: string;
  previous: DocModel;
  model: DocModel;
}

/**
 * Text is addressed across the seam by offsets into `paragraphText(block)`,
 * counted in UTF-16 code units. With no offsets, the whole block is meant.
 */
export interface DocxStoreRange {
  block: DocxBlockId;
  start?: number;
  end?: number;
}

export interface DocxStorePosition {
  block: DocxBlockId;
  offset: number;
}

export interface DocxStoreView {
  getPage?: import("./types").DocxPageResolver;
  /** Scrolls the range into view without moving the caret. */
  reveal(target: DocxStoreRange): boolean;
  select(target: DocxStoreRange): boolean;
  getContext(): {
    /**
     * Where the caret or selection is, which may run from one paragraph into
     * another. `start` equals `end` for a caret.
     */
    selection?: { start: DocxStorePosition; end: DocxStorePosition };
    /** Blocks on screen, in document order. Empty with no viewer mounted. */
    visibleBlocks: DocxBlockId[];
  };
}

export interface DocxMemoryStoreOptions {
  getPackage?: () => OoxmlPackage | undefined;
  /** Makes the store read-only, with this as the reason given. */
  readOnlyReason?: string;
  /** Undo steps kept. Default 100, the editor's own limit. */
  historyLimit?: number;
  /** Turns a model into a .docx file, for `getDocxBytes`. */
  serialize?: (model: DocModel) => Promise<ArrayBuffer>;
}

export interface DocxMemoryStore extends DocxDocumentStore {
  canUndo(): boolean;
  canRedo(): boolean;
  /** Replaces the document and forgets its undo history. */
  load(model: DocModel): void;
}

interface HistoryEntry {
  before: DocModel;
  after: DocModel;
  label?: string;
}

const DEFAULT_HISTORY_LIMIT = 100;

/**
 * Whether two models hold the same document: the very same blocks in the same
 * order, and everything else the same. It looks no deeper than that, so it can
 * miss two documents that are alike, but a yes is always right. The editor's
 * own history decides the same question the same way.
 */
function isSameDocument(a: DocModel, b: DocModel): boolean {
  if (a === b) {
    return true;
  }
  if (
    a.nodes !== b.nodes &&
    (a.nodes.length !== b.nodes.length ||
      a.nodes.some((node, index) => node !== b.nodes[index]))
  ) {
    return false;
  }
  if (a.metadata === b.metadata) {
    return true;
  }
  const left = a.metadata as Record<string, unknown>;
  const right = b.metadata as Record<string, unknown>;
  for (const key of new Set([...Object.keys(left), ...Object.keys(right)])) {
    if (left[key] === right[key]) {
      continue;
    }
    // Where each section begins is written afresh whenever blocks are added
    // or removed above it, so sections are compared by what they say.
    if (
      key !== "sections" ||
      JSON.stringify(left[key]) !== JSON.stringify(right[key])
    ) {
      return false;
    }
  }
  return true;
}

/**
 * A document with no editor attached, for a server, a script or a test.
 *
 * The store takes the model as its own. Blocks that have no id yet are given
 * one in place.
 */
export function createDocxMemoryStore(
  model: DocModel,
  options: DocxMemoryStoreOptions = {}
): DocxMemoryStore {
  let current = ensureDocModelBlockIds(model);
  let revision = 0;
  let past: HistoryEntry[] = [];
  let future: HistoryEntry[] = [];
  // The group of the newest undo step, for as long as that step is still the
  // last thing that changed the document.
  let openGroup: string | undefined;
  const listeners = new Set<(change: DocxStoreChange) => void>();
  const historyLimit = options.historyLimit ?? DEFAULT_HISTORY_LIMIT;

  const change = (
    next: DocModel,
    origin: DocxChangeOrigin,
    label: string | undefined
  ): void => {
    const previous = current;
    current = next;
    revision += 1;
    const event: DocxStoreChange = {
      revision,
      origin,
      previous,
      model: next,
      ...(label === undefined ? {} : { label }),
    };
    for (const listener of [...listeners]) {
      try {
        listener(event);
      } catch (error) {
        // The change has already happened: a listener that throws must not
        // make it look as though it failed.
        queueMicrotask(() => {
          throw error;
        });
      }
    }
  };

  const agentRevisions = createDocxAgentRevisions(options.getPackage);
  const store: DocxMemoryStore = {
    agentRevisions,
    getPackage: options.getPackage,
    getModel: () => current,
    getRevision: () => revision,
    getReadOnlyReason: () => options.readOnlyReason,

    commit(update, commitOptions = {}): boolean {
      if (options.readOnlyReason !== undefined) {
        return false;
      }
      const next = update(current);
      if (next === undefined || next === current) {
        return false;
      }
      const top = past[past.length - 1];
      const joinsGroup =
        top !== undefined &&
        commitOptions.group !== undefined &&
        commitOptions.group === openGroup;
      if (joinsGroup && isSameDocument(top.before, next)) {
        // The group has come back to where it began, as when something
        // written in a piece at a time is taken out again. Its step would
        // undo nothing, so it goes, and the group with it.
        past.pop();
        openGroup = undefined;
      } else if (joinsGroup) {
        top.after = next;
        top.label = commitOptions.label ?? top.label;
      } else {
        past.push({
          before: current,
          after: next,
          ...(commitOptions.label === undefined
            ? {}
            : { label: commitOptions.label }),
        });
        past = past.slice(-historyLimit);
        openGroup = commitOptions.group;
      }
      future = [];
      change(next, commitOptions.origin ?? "user", commitOptions.label);
      return true;
    },

    undo(): boolean {
      const entry = past.pop();
      if (!entry) {
        return false;
      }
      future.push(entry);
      openGroup = undefined;
      change(entry.before, "undo", entry.label);
      return true;
    },

    redo(): boolean {
      const entry = future.pop();
      if (!entry) {
        return false;
      }
      past.push(entry);
      openGroup = undefined;
      change(entry.after, "redo", entry.label);
      return true;
    },

    canUndo: () => past.length > 0,
    canRedo: () => future.length > 0,

    load(next: DocModel): void {
      agentRevisions.clear();
      past = [];
      future = [];
      openGroup = undefined;
      change(ensureDocModelBlockIds(next), "load", undefined);
    },

    subscribe(listener): () => void {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
  };

  const serialize = options.serialize;
  if (serialize) {
    store.getDocxBytes = async () => serialize(agentRevisions.project(current));
  }
  return store;
}
