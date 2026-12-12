import { formattingSummary, layoutSummary } from "./format";
import type {
  DocModel,
  HeadingLevel,
} from "@extend-ai/react-docx-doc-model";
import { textEditBlockers, type DocxApplyOpsOptions } from "./apply";
import {
  findDocxBlock,
  indexDocxBlocks,
  isStaleDocxBlockId,
  shortDocxBlockId,
  deletedTableCells,
  type DocxBlockEntry,
  type DocxBlockIndex,
} from "./blocks";
import {
  protectedKindsInParagraph,
  protectedKindsInTableFrame,
} from "./protect";
import { foldForMatching, occurrencesOf, paragraphText } from "./text";
import type { DocxBlockId, DocxLossPolicy, DocxProtectedKind } from "./types";

export interface DocxBlockView {
  /** The block's id in its short form. */
  id: DocxBlockId;
  type: "paragraph" | "table";
  /** Source offsets when reading a rendered page. */
  start?: number;
  end?: number;
  /** A paragraph's text, exactly as an edit has to quote it. */
  text?: string;
  heading?: HeadingLevel;
  formatting?: string;
  /** For a list item: how deeply it is nested, from 1. */
  listLevel?: number;
  rows?: number;
  columns?: number;
  /** For a block inside a table: the table and the cell, counted from 1. */
  cell?: { table: DocxBlockId; row: number; column: number };
  images?: number;
  /** Why this paragraph's text cannot be changed, when it cannot. */
  locked?: DocxProtectedKind[];
}

export interface DocxReadOptions extends DocxLossPolicy {
  /** Start at a block id or resume from a previous result's next cursor. */
  from?: DocxBlockId;
  /** Stop after about this many characters. Default 24000. */
  maxChars?: number;
  /** Return only the headings: a table of contents with ids. */
  outline?: boolean;
  formatting?: boolean;
}

export interface DocxReadResult {
  /** The blocks as text, one per line, for a model to read. */
  text: string;
  blocks: DocxBlockView[];
  /**
   * Number of paragraphs and tables in the document body. Paragraphs inside
   * table cells are not counted, though a read lists them.
   */
  total: number;
  /** Pass as `from` to read on. Absent once the end is reached. */
  next?: DocxBlockId;
}

export interface DocxFindOptions {
  caseSensitive?: boolean;
  /** Most matches to return. Default 50. */
  limit?: number;
}

export interface DocxFindMatch {
  block: DocxBlockId;
  /** The matched text exactly as the document has it: quote this to edit it. */
  text: string;
  /** Which occurrence of `text` in the block this is, from 1. */
  occurrence: number;
  /** The match with a little of the text around it. */
  context: string;
}

export interface DocxFindResult {
  matches: DocxFindMatch[];
  /** Matches in the whole document, which may be more than were returned. */
  total: number;
}

const DEFAULT_READ_CHARS = 24000;
const DEFAULT_FIND_LIMIT = 50;
const CONTEXT_CHARS = 40;

function describeBlock(
  model: DocModel,
  index: DocxBlockIndex,
  entry: DocxBlockEntry,
  options: DocxApplyOpsOptions,
  frameIsProtected: (bodyIndex: number) => boolean
): DocxBlockView {
  const view: DocxBlockView = {
    id: shortDocxBlockId(index, entry.id),
    type: entry.node.type,
  };
  if (entry.parent) {
    view.cell = {
      table: shortDocxBlockId(index, entry.parent.table),
      row: entry.parent.rowIndex + 1,
      column: entry.parent.cellIndex + 1,
    };
  }
  if (entry.node.type === "table") {
    view.rows = entry.node.rows.length;
    const deleted=deletedTableCells(entry.node);
    view.columns = Math.max(
      0,
      ...entry.node.rows.map((row,i) => row.cells.length-(deleted?.[i]?.size ?? 0))
    );
    return view;
  }

  const paragraph = entry.node;
  view.text = paragraphText(paragraph);
  if (paragraph.style?.headingLevel) {
    view.heading = paragraph.style.headingLevel;
  }
  if (paragraph.style?.numbering?.numId) {
    view.listLevel = paragraph.style.numbering.ilvl + 1;
  }
  const images = paragraph.children.filter(
    (child) => child.type === "image"
  ).length;
  if (images > 0) {
    view.images = images;
  }
  // Trying an edit on every paragraph would be wasteful: only the ones that
  // hold something worth protecting can turn out to be locked.
  const worthChecking =
    protectedKindsInParagraph(paragraph).length > 0 ||
    paragraph.children.some(
      (child) => child.type === "text" && child.fieldInstruction !== undefined
    ) ||
    (entry.cellPath !== undefined && frameIsProtected(entry.bodyIndex));
  if (worthChecking) {
    const locked = textEditBlockers(model, index, entry, options);
    if (locked.length > 0) {
      view.locked = locked;
    }
  }
  return view;
}

function renderBlock(view: DocxBlockView, depth: number): string {
  const tags: string[] = [];
  if (view.type === "table") {
    tags.push(`table ${view.rows}x${view.columns}`);
  }
  if (view.heading) {
    tags.push(`h${view.heading}`);
  }
  if (view.listLevel) {
    tags.push(view.listLevel > 1 ? `list:${view.listLevel}` : "list");
  }
  if (view.formatting) tags.push(view.formatting);
  if (view.images) {
    tags.push(view.images > 1 ? `${view.images} images` : "image");
  } else if (view.type === "paragraph" && !view.text) {
    // Said outright, so that a bare id is not taken for a line cut short.
    tags.push("empty");
  }
  if (view.locked) {
    tags.push(`locked:${view.locked.join(",")}`);
  }
  const position = view.cell ? `r${view.cell.row}c${view.cell.column} ` : "";
  const label = `${"  ".repeat(depth)}${position}[${[view.id, ...tags].join(" ")}]`;
  return view.text ? `${label} ${view.text}` : label;
}

/** Renders blocks the way `readDocx` does, for showing the result of an edit. */
export function renderDocxBlocks(
  model: DocModel,
  ids: readonly DocxBlockId[],
  options: DocxApplyOpsOptions = {}
): string[] {
  const index = indexDocxBlocks(model);
  const lines: string[] = [];
  for (const id of ids) {
    const entry = findDocxBlock(index, id);
    if (entry) {
      lines.push(
        renderBlock(
          describeBlock(model, index, entry, options, () => false),
          0
        )
      );
    }
  }
  return lines;
}

/**
 * The document as a model reads it: every paragraph and table of the body in
 * order, each with the id an edit names it by. Empty paragraphs and cells are
 * included, because they are things an edit may want to fill.
 *
 * Throws a `RangeError` when `from` names no block.
 */
export function readDocx(
  model: DocModel,
  options: DocxReadOptions = {},
  ranges?: import("./types").DocxPageLayout["ranges"]
): DocxReadResult {
  const index = indexDocxBlocks(model);
  const frames = new Map<number, boolean>();
  const frameIsProtected = (bodyIndex: number): boolean => {
    let known = frames.get(bodyIndex);
    if (known === undefined) {
      const node = model.nodes[bodyIndex];
      known =
        node?.type === "table" && protectedKindsInTableFrame(node).length > 0;
      frames.set(bodyIndex, known);
    }
    return known;
  };

  const entries = ranges?.map(range => {
    const entry = findDocxBlock(index, range.block);
    if (!entry || entry.node.type !== "paragraph") throw new RangeError("The page layout is stale.");
    return entry;
  }) ?? index.entries;
  let start = 0;
  let offset: number | undefined;
  if (options.from !== undefined) {
    let from = findDocxBlock(index, options.from);
    if (!from) {
      const cursor = /^@(\d+):(.+)$/u.exec(options.from);
      if (cursor) {
        from = findDocxBlock(index, cursor[2]!);
        offset = Number(cursor[1]);
        if (from && (!Number.isSafeInteger(offset) || from.node.type !== "paragraph" ||
            offset >= paragraphText(from.node).length)) {
          throw new RangeError("The read cursor is outside its paragraph.");
        }
      }
    }
    if (!from) {
      throw new RangeError(
        isStaleDocxBlockId(index, options.from)
          ? `No block has the id ${JSON.stringify(options.from)}. It was given out for an earlier copy of this document.`
          : `No block has the id ${JSON.stringify(options.from)}.`
      );
    }
    start = entries.indexOf(from);
    if (start < 0) throw new RangeError("The starting block is outside this page.");
  }

  const budget = options.maxChars ?? DEFAULT_READ_CHARS;
  if (!Number.isSafeInteger(budget) || budget < 1) {
    throw new RangeError("The read limit must be a positive integer.");
  }
  const blocks: DocxBlockView[] = [];
  const lines: string[] = [];
  let used = 0;
  let next: DocxBlockId | undefined;
  for (let at = start; at < entries.length; at += 1) {
    const entry = entries[at]!;
    if (
      options.outline &&
      !(entry.node.type === "paragraph" && entry.node.style?.headingLevel)
    ) {
      continue;
    }
    const view = describeBlock(model, index, entry, options, frameIsProtected);
    const depth = options.outline ? 0 : entry.depth;
    const range = ranges?.[at];
    const startOffset = (at === start ? offset : undefined) ?? range?.start ?? 0;
    if (range && (!Number.isSafeInteger(range.start) || !Number.isSafeInteger(range.end) || range.start < 0 ||
        startOffset < range.start || startOffset > range.end || range.end > (view.text?.length ?? 0))) {
      throw new RangeError("The read cursor or layout is outside the page text.");
    }
    if (view.text !== undefined) view.text = view.text.slice(startOffset, range?.end);
    if (options.formatting && entry.node.type === "paragraph") {
      const p = entry.node;
      const styles = {
        align: p.style?.align,
        ...layoutSummary(model, p),
        ...formattingSummary(p, startOffset, range?.end),
      };
      const label = Object.entries(styles)
        .filter(([, v]) => v !== undefined)
        .map(([k, v]) => k + "=" + String(v).replace(/[\[\]\n\r]/g, " "))
        .join(" ");
      const limit = Math.min(500, Math.floor(budget / 2));
      if (label && limit > 8)
        view.formatting = label.length > limit ? label.slice(0, limit - 1) + "…" : label;
    }
    let line = renderBlock(view, depth);
    if (blocks.length > 0 && used + line.length > budget) {
      next = view.id;
      break;
    }
    if (view.text && line.length > budget) {
      const labelLength = line.length - view.text.length;
      let end = Math.max(1, budget - labelLength);
      if (end < view.text.length) {
        const last = view.text.charCodeAt(end - 1);
        const following = view.text.charCodeAt(end);
        if (last >= 0xd800 && last <= 0xdbff && following >= 0xdc00 && following <= 0xdfff) {
          end += end === 1 ? 1 : -1;
        }
        if (end < view.text.length) next = `@${startOffset + end}:${view.id}`;
        view.text = view.text.slice(0, end);
        line = renderBlock(view, depth);
      }
    }
    if (range) {
      view.start = startOffset;
      view.end = startOffset + (view.text?.length ?? 0);
    }
    blocks.push(view);
    lines.push(line);
    used += line.length + 1;
    if (next !== undefined) break;
  }

  return {
    text: lines.join("\n"),
    blocks,
    total: model.nodes.length,
    ...(next === undefined ? {} : { next }),
  };
}

/** Lower-cases without changing the length, so offsets still line up. */
function foldCase(value: string): string {
  let folded = "";
  for (let at = 0; at < value.length; at += 1) {
    const lower = value[at]!.toLowerCase();
    folded += lower.length === 1 ? lower : value[at];
  }
  return folded;
}

/**
 * Finds text in the body's paragraphs. Each match comes back as the exact text
 * the document holds, with the block and occurrence an edit needs to name it.
 */
export function findInDocx(
  model: DocModel,
  query: string,
  options: DocxFindOptions = {}
): DocxFindResult {
  const fold = (value: string): string =>
    options.caseSensitive
      ? foldForMatching(value)
      : foldCase(foldForMatching(value));
  const needle = fold(query);
  const limit = options.limit ?? DEFAULT_FIND_LIMIT;
  const index = indexDocxBlocks(model);
  const matches: DocxFindMatch[] = [];
  let total = 0;
  if (!needle) {
    return { matches, total };
  }

  for (const entry of index.entries) {
    if (entry.node.type !== "paragraph") {
      continue;
    }
    const text = paragraphText(entry.node);
    for (const start of occurrencesOf(fold(text), needle)) {
      total += 1;
      if (matches.length >= limit) {
        continue;
      }
      const end = start + needle.length;
      const matched = text.slice(start, end);
      const contextStart = Math.max(0, start - CONTEXT_CHARS);
      const contextEnd = Math.min(text.length, end + CONTEXT_CHARS);
      matches.push({
        block: shortDocxBlockId(index, entry.id),
        text: matched,
        occurrence:
          occurrencesOf(text, matched).filter((other) => other < start).length +
          1,
        context: `${contextStart > 0 ? "…" : ""}${text.slice(contextStart, contextEnd)}${contextEnd < text.length ? "…" : ""}`,
      });
    }
  }
  return { matches, total };
}
