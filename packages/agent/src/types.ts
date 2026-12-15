import type { DocxParagraphLayout, DocxTextStyle } from "./format";
export type { DocxParagraphLayout, DocxTextStyle } from "./format";

import type {
  DocModel,
  HeadingLevel,
  ParagraphAlignment,
} from "@extend-ai/react-docx-doc-model";

/**
 * The contract between a document and anything that drives it without a
 * person at the keyboard. `createDocxSession` is its one implementation: it
 * runs over a `DocxDocumentStore`, which an open editor provides and which
 * `createDocxMemoryStore` provides where there is no editor. The tool layer
 * sees only this file.
 */

/**
 * A paragraph or table, named by the `blockId` it carries in the model. These
 * are the ids reported by the read and find tools. Outside the body the id
 * also identifies the containing story.
 *
 * Where an id is taken in, its short form is accepted too. That is what a
 * model is shown, with a tag identifying the current copy of the document.
 * Results and events always carry the full id.
 */
export type DocxBlockId = string;

/** A block, or quoted text inside it: the way an edit names its target. */
export interface DocxBlockTarget {
  block: DocxBlockId;
  /** Exact text in the block. Left out, the whole block is meant. */
  find?: string;
  /** 1-based index among the matches, for text that repeats in the block. */
  occurrence?: number;
}

/**
 * Text inside a paragraph is named by quoting it. A quote that no longer
 * matches is also how an edit against a stale read is caught, so no separate
 * version check is needed.
 */
export interface DocxTextTarget {
  block: DocxBlockId;
  /** Exact text. Must occur once in the block unless `occurrence` is given. */
  find: string;
  /** 1-based index among the matches, for text that repeats in the block. */
  occurrence?: number;
}

export interface DocxNewParagraph {
  /** One paragraph. A "\n" is a line break inside it, not a new paragraph. */
  text: string;
  heading?: HeadingLevel;
  align?: ParagraphAlignment;
}

export type DocxOp =
  | import("./extra-ops").ExtraOp
  | ({ op: "splitParagraph"; ids?: DocxBlockId[] } & DocxTextTarget)
  | { op: "joinParagraphs"; block: DocxBlockId; next: DocxBlockId; text?: string }
  | ({ op: "formatText"; style: DocxTextStyle } & DocxBlockTarget)
  | {
      op: "formatTableCells";
      block: DocxBlockId;
      /** One-based cell, row, column, inclusive range, or "all". */
      range: string;
      /** RGB hex color or "none" to clear shading. */
      backgroundColor: string;
    }
  | ({ op: "addComment"; text: string; author?: string; date?: string } & DocxBlockTarget)
  | {
      op: "insertTable";
      before?: DocxBlockId;
      after?: DocxBlockId;
      rows: string[][];
      table?: import("./table-ops").TableSettings;
      ids?: DocxBlockId[];
    }
  | {
      op: "editTable";
      block: DocxBlockId;
      action: "insertRow" | "deleteRow" | "insertColumn" | "deleteColumn";
      index: number;
      values?: string[];
      ids?: DocxBlockId[];
    }
  | {
      op: "insertAtOffset";
      block: DocxBlockId;
      offset: number;
      expectedText: string;
      text?: string;
      paragraphs?: DocxNewParagraph[];
      ids?: DocxBlockId[];
    }
  | ({ op: "replaceText"; replace: string } & DocxTextTarget)
  | { op: "setText"; block: DocxBlockId; text: string }
  | {
      op: "insertParagraphs";
      /** Give `after` or `before`; with neither, the paragraphs go at the end. */
      after?: DocxBlockId;
      before?: DocxBlockId;
      paragraphs: DocxNewParagraph[];
      /**
       * Ids for the new blocks, one per paragraph. Left out, they are assigned.
       * Set when a recorded batch is replayed, so that later edits which name
       * the new blocks still find them.
       */
      ids?: DocxBlockId[];
    }
  | { op: "deleteBlock"; block: DocxBlockId }
  | {
      op: "setParagraphStyle";
      block: DocxBlockId;
      /** `null` turns a heading back into body text. */
      heading?: HeadingLevel | null;
      align?: ParagraphAlignment | null;
      layout?: DocxParagraphLayout;
    };

export type DocxOpName = DocxOp["op"];

/**
 * Content the engine keeps only as long as it leaves a paragraph's original
 * markup alone. An edit that would make it rewrite the paragraph, and so drop
 * one of these, is refused instead.
 */
export type DocxProtectedKind =
  | "bookmark"
  | "comment"
  | "trackedChange"
  | "field"
  | "contentControl"
  | "pageBreak"
  | "sectionBreak"
  | "permission"
  | "drawing"
  | "customXml";

/**
 * What the host has said an edit may drop from the file. By default nothing:
 * an edit that would drop protected content is refused.
 */
export type DocxAllowedLoss = readonly DocxProtectedKind[] | "all";

export interface DocxLossPolicy {
  /**
   * Kinds of content an edit is allowed to drop from the file. By default
   * none: an edit that would drop a bookmark, a comment, a tracked change and
   * so on is refused with `protected_content`.
   */
  allowLoss?: DocxAllowedLoss;
}

/**
 * What happens to a batch when one of its edits cannot be made. "abort", the
 * default, makes the batch all-or-nothing. "skip" leaves that edit out, makes
 * the others, and reports what was left out and why.
 */
export type DocxRefusalMode = "abort" | "skip";

export type DocxOpErrorCode =
  | "invalid_op"
  | "block_not_found"
  | "text_not_found"
  | "text_ambiguous"
  /** The edit would drop content from the file. See `DocxProtectedKind`. */
  | "protected_content"
  | "unsupported_target"
  | "read_only";

export interface DocxOpError {
  /** Index of the failing op in the batch. */
  index: number;
  code: DocxOpErrorCode;
  /** Written for the model: says what is wrong and what to do next. */
  message: string;
  block?: DocxBlockId;
  /** With `protected_content`: what the edit would have dropped. */
  protected?: DocxProtectedKind[];
  /** Earlier insertions the edit would overwrite. Only the host can resolve them. */
  insertions?: { id: string; author?: string; text: string }[];
  replacement?: { before: string; after: string };
}

export interface DocxOpResult {
  /** Position of the op in the batch. */
  index: number;
  op: DocxOpName;
  /** Applied without a Word revision despite tracking being enabled. */
  untracked?: boolean;
  /** Blocks whose text or style the op changed. Empty when it changed nothing. */
  changed: DocxBlockId[];
  /** Blocks the op created, in document order. */
  created: DocxBlockId[];
  removed: DocxBlockId[];
}

/**
 * `ok: false` means the document is unchanged. Unless `onRefusal` is "skip",
 * that is what any one refused edit leads to.
 */
export type DocxApplyResult =
  | {
      ok: true;
      revision: number;
      /** One entry per edit that was made, in order. */
      results: DocxOpResult[];
      /** Edits left out under `onRefusal: "skip"`. Otherwise empty. */
      refused: DocxOpError[];
      /** Blocks changed, created or removed. */
      touched: DocxBlockId[];
      /**
       * Blocks the engine had to write out afresh instead of patching their
       * original markup. Their look is kept, but formatting they inherited
       * from a style is now set on them directly.
       */
      rewritten: DocxBlockId[];
    }
  | { ok: false; revision: number; error: DocxOpError };

export type DocxChangeOrigin = "agent" | "user" | "undo" | "redo" | "load";

export interface DocxApplyOptions {
  origin?: Extract<DocxChangeOrigin, "agent" | "user">;
  onRefusal?: DocxRefusalMode;
  /** Shown to the user, for example in an undo menu. */
  label?: string;
  /**
   * Consecutive edits with the same group key share one undo step. Pass the
   * assistant turn id here.
   */
  group?: string;
}

export interface DocxChangeEvent {
  revision: number;
  origin: DocxChangeOrigin;
  label?: string;
  /** The document before this change and after it. */
  previous: DocModel;
  model: DocModel;
  /**
   * Blocks changed, created or removed. Exact for edits made through `apply`.
   * For anything else it is worked out by comparing the two versions, the
   * first time it is read.
   */
  readonly touched: DocxBlockId[];
}

/** What only an attached viewer can do. Absent on a headless session. */
export interface DocxPageLayout {
  totalPages: number;
  /** Body paragraphs in reading order, with half-open UTF-16 text ranges. */
  ranges: Array<{ block: DocxBlockId; start: number; end: number }>;
}

export type DocxPageResolver = (page: number, model: DocModel) => DocxPageLayout;

export interface DocxAgentView {
  getPage?: DocxPageResolver;
  /** Scrolls the target into view without moving the caret. */
  reveal(target: DocxBlockTarget): boolean;
  select(target: DocxBlockTarget): boolean;
  getContext(): DocxViewContext;
}

export interface DocxViewContext {
  /**
   * What the user has selected: each paragraph the selection reaches into, in
   * order, with the part of its text that is selected. A caret is one
   * paragraph with no text. Every entry names its text the way an edit does,
   * so it can be used as the target of one.
   */
  selection?: DocxBlockTarget[];
  /** Blocks on screen, in document order. */
  visibleBlocks: DocxBlockId[];
}

export interface DocxAgentSession {
  /** Model including native revisions for review discovery. */
  getReviewModel?(): DocModel;
  getPackage?(): import("@extend-ai/react-docx-ooxml-core").OoxmlPackage | undefined;
  /**
   * The loss this session's edits are allowed to cause. Reads use it too, so
   * that a block is shown as locked exactly when an edit to it would be
   * refused.
   */
  readonly allowLoss?: DocxAllowedLoss;
  /** The current document. Models are values: an edit makes a new one. */
  getModel(): DocModel;
  /** Increases by one with every change to the document. */
  getRevision(): number;
  apply(ops: DocxOp[], options?: DocxApplyOptions): DocxApplyResult;
  /**
   * Puts the named blocks back to how they were in an earlier version of the
   * document, as one undo step, leaving every other block as it is now. This
   * is how one edit out of several is discarded, also after later edits.
   * Returns whether anything changed.
   */
  revert(base: DocModel, blocks: DocxBlockId[], options?: DocxApplyOptions): boolean;
  undo(): boolean;
  redo(): boolean;
  subscribe(listener: (event: DocxChangeEvent) => void): () => void;
  view?: DocxAgentView;
}
