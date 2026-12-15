import { formattingSummary, layoutSummary } from "./format";
import { drawingKind } from "./drawing-preview";
import { describeFields, type DocxFieldView } from "./field-ops";
import { pendingTextInsertions } from "@extend-ai/react-docx-editor-ops";
import type {
  DocModel,
  HeadingLevel,
  ImageRunNode,
  TableBorderSet,
  TableNode,
  TableRowNode,
} from "@extend-ai/react-docx-doc-model";
import { textEditBlockers, type DocxApplyOpsOptions } from "./apply";
import {
  findDocxBlock,
  indexDocxBlocks,
  isStaleDocxBlockId,
  shortDocxBlockId,
  storyOfBlock,
  deletedTableCells,
  type DocxBlockEntry,
  type DocxBlockIndex,
  type DocxStory,
  type DocxStoryLocation,
} from "./blocks";
import {
  protectedKindsInParagraph,
  protectedKindsInTableFrame,
} from "./protect";
import { foldForMatching, occurrencesOf, paragraphText } from "./text";
import { tableLook, tableMetadata } from "./table-ops";
import { cellBackground } from "./table-shading";
import type { DocxBlockId, DocxLossPolicy, DocxProtectedKind } from "./types";

function describeBorders(borders?: TableBorderSet) {
  if (!borders) return;
  const groups = new Map<string, string[]>();
  for (const [edge, line] of Object.entries(borders)) {
    if (!line) continue;
    const detail = [line.type, line.sizeEighthPt == null ? undefined : line.sizeEighthPt / 8 + "pt", line.color]
      .filter(Boolean).join("/");
    const edges = groups.get(detail) ?? [];
    edges.push(edge);
    groups.set(detail, edges);
  }
  return Array.from(groups, ([line, edges]) => edges.join(",") + ":" + line).join(" ") || undefined;
}

export interface DocxPictureView {
  index: number;
  kind: string;
  alt?: string;
  widthPx?: number;
  heightPx?: number;
  wrap: string;
  crop?: ImageRunNode["crop"];
  chartData?: ImageRunNode["chartData"];
  shape?: string;
}

export interface DocxBlockView extends Partial<DocxStoryLocation> {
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
  /** A short first-row preview in table-only reads. */
  preview?: string;
  continues?: DocxBlockId;
  continuedBy?: DocxBlockId;
  pendingInsertion?: boolean;
  /** For a block inside a table: the table and the cell, counted from 1. */
  cell?: { table: DocxBlockId; row: number; column: number };
  images?: number;
  pictures?: DocxPictureView[];
  fields?: DocxFieldView[];
  noteReferences?: { kind: "footnote" | "endnote"; id: number }[];
  /** Why this paragraph's text cannot be changed, when it cannot. */
  locked?: DocxProtectedKind[];
}

export interface DocxReadOptions extends DocxLossPolicy {
  /** Defaults to the body. Shared parts appear just once. */
  story?: DocxStory;
  /** Start at a block id or resume from a previous result's next cursor. */
  from?: DocxBlockId;
  /** Stop after about this many characters. Default 24000. */
  maxChars?: number;
  /** Return only the headings: a table of contents with ids. */
  outline?: boolean;
  /** List tables with their dimensions and a short preview. */
  tables?: boolean;
  /** Stop after this many matching blocks. */
  limit?: number;
  formatting?: boolean;
}

export interface DocxReadResult {
  /** The blocks as text, one per line, for a model to read. */
  text: string;
  blocks: DocxBlockView[];
  /**
   * Number of paragraphs and tables in the selected stories. Paragraphs inside
   * table cells are not counted, though a read lists them.
   */
  total: number;
  /** Pass as `from` to read on. Absent once the end is reached. */
  next?: DocxBlockId;
}

export interface DocxFindOptions {
  story?: DocxStory;
  caseSensitive?: boolean;
  /** Most matches to return. Default 50. */
  limit?: number;
}

export interface DocxFindMatch extends Partial<DocxStoryLocation> {
  block: DocxBlockId;
  cell?: DocxBlockView["cell"];
  continues?: DocxBlockId;
  continuedBy?: DocxBlockId;
  /** The matched text exactly as the document has it: quote this to edit it. */
  text: string;
  /** Which occurrence of `text` in the block this is, from 1. */
  occurrence: number;
  /** The match with a little of the text around it. */
  context: string;
}

export interface DocxFindResult {
  matches: DocxFindMatch[];
  /** Separate from text matches since these require property edits. */
  metadata?: Array<{ block: DocxBlockId; field: "caption" | "description" | "alt"; imageIndex?: number; context: string }>;
  /** Matches throughout the selected stories, which may be more than were returned. */
  total: number;
}

const DEFAULT_READ_CHARS = 24000;
const DEFAULT_FIND_LIMIT = 50;
const CONTEXT_CHARS = 40;

function headerLabels(row: TableRowNode) {
  return row.cells.map(cell => cell.nodes
    .map(node => node.type === "paragraph" ? paragraphText(node) : "")
    .join(" ").trim().replace(/\s+/g, " ").toLowerCase());
}

function tableLinks(model: DocModel, index: DocxBlockIndex) {
  const links = new Map<string, Pick<DocxBlockView, "continues" | "continuedBy">>();
  if (!model.nodes.some(n => n.type === "table" && n.reviewRows?.length)) return links;
  const boundaries = new Set(model.metadata.sections?.map(section => section.startNodeIndex));
  let previous: TableNode | undefined;
  for (const [i, node] of model.nodes.entries()) {
    if (boundaries.has(i)) previous = undefined;
    if (node.type === "paragraph") {
      if (previous && (paragraphText(node).trim() || node.children.some(child => child.type !== "text") ||
          /<w:(?:sectPr|br|drawing|pict)\b/.test(node.sourceXml ?? ""))) previous = undefined;
      continue;
    }
    const prior = previous;
    previous = node;
    if (!prior?.blockId || !node.blockId || !prior.rows.length || !node.rows.length) continue;
    const grid = node.style?.columnWidthsTwips;
    const earlier = prior.style?.columnWidthsTwips;
    if (!grid?.length || earlier?.length !== grid.length || grid.some((v, c) => v !== earlier[c]) ||
        node.style?.styleId !== prior.style?.styleId || node.style?.floating || prior.style?.floating) continue;
    const header = node.reviewRows?.find(row => row.sourceIndex === 0)?.row;
    if (!header || header.cells.length !== prior.rows[0]!.cells.length) continue;
    const first = headerLabels(prior.reviewRows?.find(row => row.sourceIndex === 0)?.row ?? prior.rows[0]!);
    if (!first.some(Boolean) || !headerLabels(header).every((v, c) => v === first[c])) continue;
    links.set(prior.blockId, { ...links.get(prior.blockId), continuedBy: shortDocxBlockId(index, node.blockId) });
    links.set(node.blockId, { continues: shortDocxBlockId(index, prior.blockId) });
  }
  return links;
}

function cellLocation(index: DocxBlockIndex, parent: NonNullable<DocxBlockEntry["parent"]>) {
  return { table: shortDocxBlockId(index, parent.table), row: parent.rowIndex + 1, column: parent.cellIndex + 1 };
}

function describeBlock(
  model: DocModel,
  index: DocxBlockIndex,
  entry: DocxBlockEntry,
  options: DocxApplyOpsOptions,
  frameIsProtected: (table: TableNode) => boolean,
  details = false
): DocxBlockView {
  const view: DocxBlockView = {
    id: shortDocxBlockId(index, entry.id),
    type: entry.node.type,
    ...entry.story?.location,
  };
  if (entry.parent) {
    view.cell = cellLocation(index, entry.parent);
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
  for (const child of paragraph.children) {
    if (child.type === "text" && child.noteReference) {
      (view.noteReferences ??= []).push({ ...child.noteReference });
    }
    if (child.type !== "image") continue;
    view.images = (view.images ?? 0) + 1;
    if (!details) continue;
    const pictures = view.pictures ??= [];
    const { alt, widthPx, heightPx, chartData, floating } = child;
    const crop = child.crop ?? child.presentation?.sourceRectangle;
    const wrap = floating?.wrapType === "none"
      ? floating.behindDocument ? "behindText" : "inFrontOfText"
      : floating?.wrapType ?? "inline";
    const kind = drawingKind(child) ?? child.semanticKind ?? "picture";
    const shape = kind === "shape" && child.sourceXml?.match(/<a:prstGeom\b[^>]*\bprst=["']([^"']+)["']/)?.[1];
    pictures.push({
      index: pictures.length + 1, kind, alt, widthPx, heightPx,
      wrap, ...(crop && Object.keys(crop).length && { crop: { ...crop } }),
      ...(chartData && { chartData: structuredClone(chartData) }), ...(shape && { shape }),
    });
  }
  if (details) {
    const fields = describeFields(paragraph);
    if (fields.length) view.fields = fields;
  }
  // Trying an edit on every paragraph would be wasteful: only the ones that
  // hold something worth protecting can turn out to be locked.
  const owner = (entry.story?.nodes ?? model.nodes)[entry.bodyIndex];
  const worthChecking =
    protectedKindsInParagraph(paragraph).length > 0 ||
    paragraph.children.some(
      (child) => child.type === "text" && child.fieldInstruction !== undefined
    ) ||
    (entry.cellPath !== undefined && owner?.type === "table" && frameIsProtected(owner));
  if (worthChecking) {
    const context = entry.story ? { ...model, nodes: entry.story.nodes } : model;
    const locked = textEditBlockers(context, index, entry, options);
    if (locked.length > 0) {
      view.locked = locked;
    } else if (options.allowLoss !== "all" && !options.allowLoss?.includes("trackedChange") &&
      pendingTextInsertions(paragraph).length) {
      view.pendingInsertion = true;
    }
  }
  return view;
}

function describePicture({ chartData, ...picture }: DocxPictureView): string {
  const series = chartData?.series.slice(0, 5).map(({ name, chartType, points }) => {
    const sample = points.slice(0, 20);
    return {
      name, chartType,
      categories: sample.map(point => point.categories?.[0]?.label ?? point.x),
      values: sample.map(point => point.value ?? point.y),
      ...(sample.length < points.length && { totalPoints: points.length }),
    };
  });
  return JSON.stringify({
    ...picture, title: chartData?.title, series,
    ...(chartData && chartData.series.length > 5 && { totalSeries: chartData.series.length }),
  });
}

function renderBlock(view: DocxBlockView, depth: number, includeTable = false, detailLimit = 0): string {
  const tags: string[] = [];
  if (view.story) tags.push("story=" + view.story);
  if (view.sections) tags.push("sections=" + view.sections.join(","));
  else if (view.section) tags.push("section=" + view.section);
  if (view.variant) tags.push("variant=" + view.variant);
  if (view.noteId !== undefined) tags.push("noteId=" + view.noteId);
  for (const ref of view.noteReferences ?? []) tags.push(ref.kind + "=" + ref.id);
  if (view.cell && includeTable) tags.push("table=" + view.cell.table);
  if (view.type === "table") {
    tags.push(`table ${view.rows}x${view.columns}`);
  }
  if (view.continues) tags.push(`continues=${view.continues}`);
  if (view.continuedBy) tags.push(`continuedBy=${view.continuedBy}`);
  if (view.pendingInsertion) tags.push("pending-insertion");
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
  if (detailLimit > 0) {
    const add = (tag: string) => {
      if (tag.length > detailLimit) {
        tags.push(tag.slice(0, detailLimit - 1) + "…");
        return false;
      }
      tags.push(tag);
      detailLimit -= tag.length + 1;
      return detailLimit > 0;
    };
    for (const picture of view.pictures ?? []) {
      if (!add("image=" + describePicture(picture))) {
        detailLimit = 0;
        break;
      }
    }
    for (const field of view.fields ?? []) {
      if (detailLimit < 1 || !add("field=" + JSON.stringify(field))) break;
    }
  }
  const position = view.cell ? `r${view.cell.row}c${view.cell.column} ` : "";
  const label = `${"  ".repeat(depth)}${position}[${[view.id, ...tags].join(" ")}]`;
  if (view.preview) return label + " " + JSON.stringify(view.preview);
  return view.text ? `${label} ${view.text}` : label;
}

/** Renders blocks the way `readDocx` does, for showing the result of an edit. */
export function renderDocxBlocks(
  model: DocModel,
  ids: readonly DocxBlockId[],
  options: DocxApplyOpsOptions = {},
  supplied?: DocxBlockIndex
): string[] {
  const lines: string[] = [];
  const index = supplied ?? indexDocxBlocks(model, ids.some(storyOfBlock) ? "all" : "body");
  let extended: DocxBlockIndex | undefined;
  for (const id of ids) {
    let entry = findDocxBlock(extended ?? index, id);
    if (!entry && supplied && !extended && storyOfBlock(id)) {
      extended = indexDocxBlocks(model, "all");
      entry = findDocxBlock(extended, id);
    }
    if (entry) {
      lines.push(
        renderBlock(
          describeBlock(model, extended ?? index, entry, options, () => false),
          0
        )
      );
    }
  }
  return lines;
}

/**
 * The document as a model reads it: every paragraph and table in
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
  if (options.limit !== undefined && (!Number.isSafeInteger(options.limit) || options.limit < 1))
    throw new RangeError("The block limit must be a positive integer.");
  if (options.tables && (options.outline || ranges))
    throw new RangeError("Use tables separately from outline or page.");
  if (ranges && options.story && options.story !== "body")
    throw new RangeError("Only the document body can be read by page.");
  const index = indexDocxBlocks(model, options.story);
  const frames = new Map<TableNode, boolean>();
  const links = tableLinks(model, index);
  const frameIsProtected = (node: TableNode): boolean => {
    let known = frames.get(node);
    if (known === undefined) {
      known = protectedKindsInTableFrame(node).length > 0;
      frames.set(node, known);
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
  const shownTables = new Set<string>();
  let used = 0;
  let next: DocxBlockId | undefined;
  for (let at = start; at < entries.length; at += 1) {
    const entry = entries[at]!;
    if (options.tables && entry.node.type !== "table") continue;
    if (
      options.outline &&
      !(entry.node.type === "paragraph" && entry.node.style?.headingLevel)
    ) {
      continue;
    }
    if (blocks.length === options.limit) {
      next = shortDocxBlockId(index, entry.id);
      break;
    }
    const view = describeBlock(model, index, entry, options, frameIsProtected, options.formatting);
    const includeTable = !!view.cell && !shownTables.has(view.cell.table);
    if (view.cell) shownTables.add(view.cell.table);
    if (view.type === "table") shownTables.add(view.id);
    if (options.tables && entry.node.type === "table" && entry.node.rows[0]) {
      const deleted = deletedTableCells(entry.node)?.[0];
      const first = entry.node.rows[0].cells.filter((_, i) => !deleted?.has(i));
      const preview = first.map(cell => cell.nodes
        .map(n => n.type === "paragraph" ? paragraphText(n) : "")
        .join(" ").replace(/\s+/g, " ").trim()).join(" | ");
      const length = Math.min(120, Math.floor(budget / 2));
      view.preview = preview.length > length ? preview.slice(0, length) + "…" : preview;
    }
    const table = ranges ? entry.parent?.table : entry.id;
    if (table && links.has(table)) Object.assign(view, links.get(table));
    const depth = options.outline ? 0 : entry.depth;
    const range = ranges?.[at];
    const startOffset = (at === start ? offset : undefined) ?? range?.start ?? 0;
    if (range && (!Number.isSafeInteger(range.start) || !Number.isSafeInteger(range.end) || range.start < 0 ||
        startOffset < range.start || startOffset > range.end || range.end > (view.text?.length ?? 0))) {
      throw new RangeError("The read cursor or layout is outside the page text.");
    }
    if (view.text !== undefined) view.text = view.text.slice(startOffset, range?.end);
    if (options.formatting) {
      const p = entry.node;
      const parent = entry.parent;
      const owner = parent && index.byId.get(parent.table)?.node;
      const column = entry.depth === 1 ? entry.cellPath?.cellIndex : parent?.cellIndex;
      const row = owner?.type === "table" && parent ? owner.rows[parent.rowIndex] : undefined;
      const cell = column !== undefined ? row?.cells[column]?.style : undefined;
      const styles = p.type === "table" ? {
        ...tableMetadata(p),
        styleId: p.style?.styleId,
        alignment: p.style?.alignment,
        layout: p.style?.layout,
        widthTwips: p.style?.widthTwips,
        borders: describeBorders(p.style?.borders),
        look: JSON.stringify(tableLook(p.style)),
        cellSpacingTwips: p.style?.cellSpacingTwips,
        cellMarginTwips: JSON.stringify(p.style?.cellMarginTwips),
        columnWidthsTwips: p.style?.columnWidthsTwips,
      } : {
        cellFill: owner?.type === "table" && parent && column !== undefined
          ? cellBackground(owner, parent.rowIndex, column) : undefined,
        cellBorders: describeBorders(cell?.borders),
        cellMarginTwips: JSON.stringify(cell?.marginTwips),
        rowHeightTwips: row?.style?.heightTwips,
        isHeader: row?.style?.isHeader,
        gridSpan: cell?.gridSpan,
        rowSpan: cell?.rowSpan,
        vMergeContinuation: cell?.vMergeContinuation,
        cellVerticalAlign: cell?.verticalAlign,
        styleId: p.style?.styleId,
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
    const detailLimit = options.formatting ? Math.min(4000, Math.floor(budget / 2)) : 0;
    let line = renderBlock(view, depth, includeTable, detailLimit);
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
        line = renderBlock(view, depth, includeTable, detailLimit);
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
    total: options.story && options.story !== "body"
      ? index.entries.reduce((n, entry) => n + Number(entry.depth === 0), 0)
      : model.nodes.length,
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
 * Finds text in the selected stories. Each match comes back as the exact text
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
  const index = indexDocxBlocks(model, options.story);
  const matches: DocxFindMatch[] = [];
  const links = tableLinks(model, index);
  let total = 0;
  if (!needle) {
    return { matches, total };
  }

  const metadata: NonNullable<DocxFindResult["metadata"]> = [];
  for (const entry of index.entries) {
    function check(field: "caption" | "description" | "alt", value?: string, imageIndex?: number) {
      if (!value || metadata.length >= limit) return;
      const at = fold(value).indexOf(needle);
      if (at < 0) return;
      metadata.push({
        block: shortDocxBlockId(index, entry.id), field, imageIndex,
        context: value.slice(Math.max(0, at - CONTEXT_CHARS), at + needle.length + CONTEXT_CHARS),
      });
    }
    if (entry.node.type === "table") {
      const props = tableMetadata(entry.node);
      check("caption", props.caption);
      check("description", props.description);
    }
    if (entry.node.type === "paragraph") {
      let imageIndex = 0;
      for (const child of entry.node.children) {
        if (child.type === "image") check("alt", child.alt, ++imageIndex);
      }
    }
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
        ...entry.story?.location,
        ...(entry.parent && { cell: cellLocation(index, entry.parent), ...links.get(entry.parent.table) }),
        text: matched,
        occurrence:
          occurrencesOf(text, matched).filter((other) => other < start).length +
          1,
        context: `${contextStart > 0 ? "…" : ""}${text.slice(contextStart, contextEnd)}${contextEnd < text.length ? "…" : ""}`,
      });
    }
  }
  return { matches, total, ...(metadata.length && { metadata }) };
}
