import type {
  DocModel,
  ParagraphNode,
} from "@extend-ai/react-docx-doc-model";
import type {
  DocxEditorSelection,
  DocxTextRange,
  DocxTextRangeBoundary,
  DocxTextRangeLocation,
} from "./editor";

/**
 * The editor's document as something code can drive without going through the
 * toolbar: one object that lasts as long as the editor does, whose methods
 * always act on the document as it is at the moment of the call.
 *
 * The controller `useDocxEditor` returns is rebuilt on every render and its
 * commands act on the selection. Scripts can edit the model directly.
 */
export interface DocxDocumentStore {
  readonly projection: DocxProjectionHost;
  getPackage(): import("@extend-ai/react-docx-ooxml-core").OoxmlPackage | undefined;
  /** The current document. Models are values: an edit makes a new one. */
  getModel(): DocModel;
  /** Increases by one with every change to the document, whoever made it. */
  getRevision(): number;
  /** Why the document cannot be edited, when it cannot. */
  getReadOnlyReason(): string | undefined;
  /**
   * Runs `update` against the current document and commits what it returns as
   * one change and one undo step. Returning nothing, or the model it was
   * given, commits nothing.
   *
   * The person editing is not disturbed: their caret stays on the text it was
   * on, nothing scrolls, and focus stays where it is.
   */
  commit(
    update: (model: DocModel) => DocModel | undefined,
    options?: DocxStoreCommitOptions
  ): boolean;
  undo(): boolean;
  redo(): boolean;
  canUndo(): boolean;
  canRedo(): boolean;
  /**
   * Hears about every change to the document: commits made here, the user's
   * own typing and toolbar commands, undo, redo and a newly loaded file.
   */
  subscribe(listener: (change: DocxStoreChange) => void): () => void;
  getDocxBytes(): Promise<ArrayBuffer>;
  view: DocxStoreView;
}

export type DocxStoreChangeOrigin = "external" | "user" | "undo" | "redo" | "load";

export interface DocxStoreCommitOptions {
  /** Who the change is made for. Default "user". */
  origin?: "external" | "user";
  /** Shown in the editor's status line. */
  label?: string;
  /**
   * Consecutive commits with the same key share one undo step.
   */
  group?: string;
}

export interface DocxStoreChange {
  revision: number;
  origin: DocxStoreChangeOrigin;
  label?: string;
  previous: DocModel;
  model: DocModel;
}

/** A block, or a stretch of text in a paragraph, by UTF-16 offsets. */
export interface DocxStoreRange {
  block: string;
  start?: number;
  end?: number;
}

export interface DocxStorePosition {
  block: string;
  offset: number;
}

export interface DocxStoreViewContext {
  /** Where the caret or selection is. `start` equals `end` for a caret. */
  selection?: { start: DocxStorePosition; end: DocxStorePosition };
  /** Blocks on screen, in document order. Empty when no viewer is mounted. */
  visibleBlocks: string[];
}

export interface DocxPageLayout {
  totalPages: number;
  ranges: Array<{ block: string; start: number; end: number }>;
}

export type DocxPageResolver = (page: number, model: DocModel) => DocxPageLayout;

export interface DocxModelProjection {
  subscribe(listener: () => void): () => void;
  clear(): void;
  project(model: DocModel): DocModel;
  preview?(model: DocModel): DocModel;
}

export interface DocxProjectionHost extends DocxModelProjection {
  version(): number;
  attach(projection: DocxModelProjection): () => void;
}

export function createDocxProjectionHost(): DocxProjectionHost {
  let current: DocxModelProjection | undefined;
  let version = 0;
  const listeners = new Set<() => void>();
  function notify() {
    version++;
    for (const listener of listeners) listener();
  }
  return {
    version: () => version,
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    attach(projection) {
      if (current) throw new Error("A document projection is already attached.");
      const unsubscribe = projection.subscribe(notify);
      current = projection;
      notify();
      return () => {
        if (current !== projection) return;
        unsubscribe();
        current = undefined;
        notify();
      };
    },
    clear: () => current?.clear(),
    project: model => current?.project(model) ?? model,
    preview: model => current?.preview?.(model) ?? current?.project(model) ?? model,
  };
}

/** What needs a mounted viewer. Each returns false when it could not act. */
export interface DocxStoreView {
  getPage?: DocxPageResolver;
  /** Scrolls the target into view. */
  reveal(target: DocxStoreRange): boolean;
  /** Selects the target, as the user would by dragging over it. */
  select(target: DocxStoreRange): boolean;
  getContext(): DocxStoreViewContext;
}

export interface DocxStoreChangeHub {
  subscribe(listener: (change: DocxStoreChange) => void): () => void;
  hasListeners(): boolean;
  /** Queues a change. Nothing is delivered until `flush`. */
  push(change: DocxStoreChange): void;
  /**
   * Delivers queued changes in order. A listener that changes the document
   * from inside its callback has that change delivered after the current one,
   * never in the middle of it.
   */
  flush(): void;
}

export function createDocxStoreChangeHub(): DocxStoreChangeHub {
  const listeners = new Set<(change: DocxStoreChange) => void>();
  const queue: DocxStoreChange[] = [];
  let flushing = false;

  return {
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    hasListeners: () => listeners.size > 0,
    push(change) {
      if (listeners.size > 0) {
        queue.push(change);
      }
    },
    flush() {
      if (flushing) {
        return;
      }
      flushing = true;
      try {
        while (queue.length > 0) {
          const change = queue.shift()!;
          for (const listener of [...listeners]) {
            try {
              listener(change);
            } catch (error) {
              // The change has already happened. Report the listener's error
              // without letting it stop the others or look like a failed edit.
              queueMicrotask(() => {
                throw error;
              });
            }
          }
        }
      } finally {
        flushing = false;
      }
    },
  };
}

function paragraphAtLocation(
  model: DocModel,
  location: DocxTextRangeLocation
): ParagraphNode | undefined {
  if (location.kind === "paragraph") {
    const node = model.nodes[location.nodeIndex];
    return node?.type === "paragraph" ? node : undefined;
  }
  const table = model.nodes[location.tableIndex];
  if (table?.type !== "table") {
    return undefined;
  }
  const cell = table.rows[location.rowIndex]?.cells[location.cellIndex];
  let paragraphIndex = 0;
  for (const node of cell?.nodes ?? []) {
    if (node.type !== "paragraph") {
      continue;
    }
    if (paragraphIndex === location.paragraphIndex) {
      return node;
    }
    paragraphIndex += 1;
  }
  return undefined;
}

export interface DocxCursorTargetIndex {
  /** Every paragraph a caret can be placed in, by block id. */
  paragraphs: Map<string, DocxTextRangeLocation>;
  /** Body-level blocks, by block id. */
  bodyIndexes: Map<string, number>;
}

/** Where each block is, in the positions the editor's selection uses. */
export function indexDocxCursorTargets(model: DocModel): DocxCursorTargetIndex {
  const paragraphs = new Map<string, DocxTextRangeLocation>();
  const bodyIndexes = new Map<string, number>();

  model.nodes.forEach((node, nodeIndex) => {
    if (node.blockId && !bodyIndexes.has(node.blockId)) {
      bodyIndexes.set(node.blockId, nodeIndex);
    }
    if (node.type === "paragraph") {
      if (node.blockId && !paragraphs.has(node.blockId)) {
        paragraphs.set(node.blockId, { kind: "paragraph", nodeIndex });
      }
      return;
    }
    node.rows.forEach((row, rowIndex) => {
      row.cells.forEach((cell, cellIndex) => {
        let paragraphIndex = 0;
        for (const child of cell.nodes) {
          if (child.type !== "paragraph") {
            continue;
          }
          if (child.blockId && !paragraphs.has(child.blockId)) {
            paragraphs.set(child.blockId, {
              kind: "table-cell",
              tableIndex: nodeIndex,
              rowIndex,
              cellIndex,
              paragraphIndex,
            });
          }
          paragraphIndex += 1;
        }
      });
    });
  });

  return { paragraphs, bodyIndexes };
}

/** The paragraph at a selection location and the id it is known by. */
export function docxBlockAtLocation(
  model: DocModel,
  location: DocxTextRangeLocation
): { paragraph: ParagraphNode; block: string } | undefined {
  const paragraph = paragraphAtLocation(model, location);
  return paragraph?.blockId
    ? { paragraph, block: paragraph.blockId }
    : undefined;
}

/**
 * Where an offset into `before` belongs in `after`, when one stretch of the
 * text was replaced. Text ahead of the change keeps its offset, text behind
 * it moves with it, and an offset inside the replaced stretch goes to its end.
 */
export function shiftOffsetThroughTextChange(
  before: string,
  after: string,
  offset: number
): number {
  if (before === after) {
    return offset;
  }
  const shortest = Math.min(before.length, after.length);
  let prefix = 0;
  while (
    prefix < shortest &&
    before.charCodeAt(prefix) === after.charCodeAt(prefix)
  ) {
    prefix += 1;
  }
  let suffix = 0;
  while (
    suffix < shortest - prefix &&
    before.charCodeAt(before.length - 1 - suffix) ===
      after.charCodeAt(after.length - 1 - suffix)
  ) {
    suffix += 1;
  }
  if (offset <= prefix) {
    return offset;
  }
  if (offset >= before.length - suffix) {
    return offset + (after.length - before.length);
  }
  return after.length - suffix;
}

function sameLocation(
  a: DocxTextRangeLocation,
  b: DocxTextRangeLocation
): boolean {
  if (a.kind === "paragraph" || b.kind === "paragraph") {
    return (
      a.kind === "paragraph" &&
      b.kind === "paragraph" &&
      a.nodeIndex === b.nodeIndex
    );
  }
  return (
    a.tableIndex === b.tableIndex &&
    a.rowIndex === b.rowIndex &&
    a.cellIndex === b.cellIndex &&
    a.paragraphIndex === b.paragraphIndex
  );
}

function bodyIndexOfLocation(location: DocxTextRangeLocation): number {
  return location.kind === "paragraph"
    ? location.nodeIndex
    : location.tableIndex;
}

export interface DocxCursor {
  selection: DocxEditorSelection;
  activeTextRange?: DocxTextRange;
}

/**
 * Carries the caret and selection across a change to the document that the
 * person holding them did not make.
 *
 * The editor's selection names a paragraph by its position, so an edit that
 * adds or removes blocks above the caret would otherwise leave it sitting in
 * a different paragraph. Here each end of the selection follows its block by
 * id, and moves with the text when the edit is inside that paragraph. When the
 * block itself was removed, the caret goes to the nearest block that is left.
 *
 * Returns the cursor it was given when nothing about it has to change.
 */
export function remapDocxCursor(
  previous: DocModel,
  next: DocModel,
  cursor: DocxCursor,
  textOf: (paragraph: ParagraphNode) => string
): DocxCursor {
  if (previous === next) {
    return cursor;
  }
  let nextIndex: DocxCursorTargetIndex | undefined;
  const targets = (): DocxCursorTargetIndex =>
    (nextIndex ??= indexDocxCursorTargets(next));

  /** Where the body block at `bodyIndex` ended up, or the nearest survivor. */
  const mapBodyIndex = (
    bodyIndex: number
  ): { index: number; exact: boolean; after: boolean } | undefined => {
    const exactId = previous.nodes[bodyIndex]?.blockId;
    const exact =
      exactId === undefined ? undefined : targets().bodyIndexes.get(exactId);
    if (exact !== undefined) {
      return { index: exact, exact: true, after: false };
    }
    if (exactId === undefined && bodyIndex < next.nodes.length) {
      // A block that was never given an id cannot be followed: leave it be.
      return { index: bodyIndex, exact: true, after: false };
    }
    for (let at = bodyIndex + 1; at < previous.nodes.length; at += 1) {
      const id = previous.nodes[at]?.blockId;
      const found = id === undefined ? undefined : targets().bodyIndexes.get(id);
      if (found !== undefined) {
        return { index: found, exact: false, after: true };
      }
    }
    for (let at = bodyIndex - 1; at >= 0; at -= 1) {
      const id = previous.nodes[at]?.blockId;
      const found = id === undefined ? undefined : targets().bodyIndexes.get(id);
      if (found !== undefined) {
        return { index: found, exact: false, after: false };
      }
    }
    return undefined;
  };

  const mapBoundary = (
    boundary: DocxTextRangeBoundary
  ): DocxTextRangeBoundary => {
    const source = paragraphAtLocation(previous, boundary.location);
    const mapped = source?.blockId
      ? targets().paragraphs.get(source.blockId)
      : undefined;
    if (source && mapped) {
      const target = paragraphAtLocation(next, mapped);
      const offset =
        target && target !== source
          ? shiftOffsetThroughTextChange(
              textOf(source),
              textOf(target),
              boundary.offset
            )
          : boundary.offset;
      return sameLocation(mapped, boundary.location) &&
        offset === boundary.offset
        ? boundary
        : { location: mapped, offset };
    }
    if (source && !source.blockId) {
      return boundary;
    }

    // The paragraph is gone. Stay in its table if that is still there,
    // otherwise go to the nearest block that survived.
    const body = mapBodyIndex(bodyIndexOfLocation(boundary.location));
    if (!body) {
      return { location: { kind: "paragraph", nodeIndex: 0 }, offset: 0 };
    }
    if (boundary.location.kind === "table-cell" && body.exact) {
      return {
        location: { ...boundary.location, tableIndex: body.index },
        offset: 0,
      };
    }
    const node = next.nodes[body.index];
    if (node?.type === "paragraph") {
      return {
        location: { kind: "paragraph", nodeIndex: body.index },
        offset: body.after ? 0 : textOf(node).length,
      };
    }
    return {
      location: {
        kind: "table-cell",
        tableIndex: body.index,
        rowIndex: 0,
        cellIndex: 0,
        paragraphIndex: 0,
      },
      offset: 0,
    };
  };

  const mapSelection = (selection: DocxEditorSelection): DocxEditorSelection => {
    const bodyIndex =
      selection.kind === "paragraph"
        ? selection.nodeIndex
        : selection.tableIndex;
    const body = mapBodyIndex(bodyIndex);
    if (!body || body.index === bodyIndex) {
      return selection;
    }
    if (selection.kind === "table-cell" && body.exact) {
      return { ...selection, tableIndex: body.index };
    }
    const node = next.nodes[body.index];
    return node?.type === "table"
      ? {
          kind: "table-cell",
          tableIndex: body.index,
          rowIndex: 0,
          cellIndex: 0,
        }
      : { kind: "paragraph", nodeIndex: body.index };
  };

  const range = cursor.activeTextRange;
  if (!range) {
    const selection = mapSelection(cursor.selection);
    return selection === cursor.selection ? cursor : { selection };
  }

  const start = mapBoundary(range.start);
  const end = mapBoundary(range.end);
  if (start === range.start && end === range.end) {
    return cursor;
  }
  return {
    selection:
      start.location.kind === "paragraph"
        ? { kind: "paragraph", nodeIndex: start.location.nodeIndex }
        : {
            kind: "table-cell",
            tableIndex: start.location.tableIndex,
            rowIndex: start.location.rowIndex,
            cellIndex: start.location.cellIndex,
          },
    activeTextRange: { start, end },
  };
}
