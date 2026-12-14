import {
  allocateBlockId,
  type DocModel,
  type DocNode,
  type DocumentSection,
  type HeadingLevel,
  type ParagraphAlignment,
  type ParagraphNode,
  type ParagraphStyle,
  type TableNode,
  type TextRunNode,
  type TextStyle,
} from "@extend-ai/react-docx-doc-model";
import {
  createParagraphComment,
  pendingTextInsertions,
  provenanceOf,
  replaceTableCellParagraph,
  splitParagraphChildrenAtTextOffsets,
  updateParagraphText,
  updateTableCellParagraphTextRecursive,
} from "@extend-ai/react-docx-editor-ops";
import {
  findDocxBlock,
  isStaleDocxBlockId,
  indexDocxBlocks,
  paragraphAtCellPath,
  shortDocxBlockId,
  type DocxBlockEntry,
  type DocxBlockIndex,
} from "./blocks";
import {
  describeProtectedKinds,
  openRangeKinds,
  protectedKindsInParagraph,
  protectedKindsInTableFrame,
  protectedTableContents,
  withoutAllowed,
} from "./protect";
import { changeLayout, formatRuns, paragraphLayout, textStyle } from "./format";
import { formatSource } from "./source-format";
import { splitParagraphSource } from "./split-paragraph";
import { replaceNestedTable, shadeTable } from "./table-shading";
import { anchoredChildren, locateQuote, paragraphText } from "./text";
import type {
  DocxBlockId,
  DocxLossPolicy,
  DocxNewParagraph,
  DocxOp,
  DocxOpError,
  DocxOpErrorCode,
  DocxOpResult,
  DocxProtectedKind,
  DocxRefusalMode,
} from "./types";

export interface DocxApplyOpsOptions extends DocxLossPolicy {
  onRefusal?: DocxRefusalMode;
}

/** A run of body blocks added or taken away, for remapping a caret. */
export interface DocxBodyEdit {
  /** Index in `model.nodes`, as it was just before this edit. */
  index: number;
  inserted: number;
  removed: number;
}

export type DocxApplyOpsResult =
  | {
      ok: true;
      /** The edited document. The model passed in is never changed. */
      model: DocModel;
      /** One entry per edit that was made, in order. */
      results: DocxOpResult[];
      touched: DocxBlockId[];
      rewritten: DocxBlockId[];
      bodyEdits: DocxBodyEdit[];
      /** Edits left out under `onRefusal: "skip"`. Otherwise empty. */
      refused: DocxOpError[];
    }
  | { ok: false; error: DocxOpError };

class OpFailure extends Error {
  constructor(
    readonly code: DocxOpErrorCode,
    message: string,
    readonly detail: Pick<DocxOpError, "block" | "protected" | "insertions" | "replacement"> = {}
  ) {
    super(message);
  }
}

interface Step {
  model: DocModel;
  result: Omit<DocxOpResult, "index">;
  rewritten?: DocxBlockId[];
  bodyEdit?: DocxBodyEdit;
}

export const OP_NAMES = [
  "replaceText",
  "setText",
  "insertParagraphs",
  "deleteBlock",
  "setParagraphStyle",
  "formatText",
  "insertTable",
  "editTable",
  "formatTableCells",
  "addComment",
  "splitParagraph",
  "joinParagraphs",
] as const;
const ALIGNMENTS = ["left", "center", "right", "justify"] as const;
const CONTROL_CHARACTERS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/;
const MESSAGE_TEXT_LIMIT = 240;

function invalid(message: string): OpFailure {
  return new OpFailure("invalid_op", message);
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function quoted(text: string): string {
  return JSON.stringify(
    text.length > MESSAGE_TEXT_LIMIT
      ? `${text.slice(0, MESSAGE_TEXT_LIMIT)}…`
      : text
  );
}

function blockId(
  source: Record<string, unknown>,
  key: string,
  required: true
): string;
function blockId(
  source: Record<string, unknown>,
  key: string,
  required: false
): string | undefined;
function blockId(
  source: Record<string, unknown>,
  key: string,
  required: boolean
): string | undefined {
  const value = source[key];
  if ((value === undefined || value === null) && !required) {
    return undefined;
  }
  if (typeof value !== "string" || value.length === 0) {
    throw invalid(
      `"${key}" must be a block id, copied from a read or find result.`
    );
  }
  return value;
}

function documentText(source: Record<string, unknown>, key: string): string {
  const value = source[key];
  if (typeof value !== "string") {
    throw invalid(`"${key}" must be a string.`);
  }
  const text = value.replace(/\r\n?/g, "\n");
  if (CONTROL_CHARACTERS.test(text)) {
    throw invalid(
      `"${key}" contains control characters, which a document cannot hold.`
    );
  }
  return text;
}

function headingLevel(value: unknown): HeadingLevel {
  if (
    typeof value !== "number" ||
    !Number.isInteger(value) ||
    value < 1 ||
    value > 9
  ) {
    throw invalid('"heading" must be a whole number from 1 to 9.');
  }
  return value as HeadingLevel;
}

function alignment(value: unknown): ParagraphAlignment {
  if (!ALIGNMENTS.includes(value as ParagraphAlignment)) {
    throw invalid(`"align" must be one of ${ALIGNMENTS.join(", ")}.`);
  }
  return value as ParagraphAlignment;
}

function newParagraphSpec(value: unknown): DocxNewParagraph {
  if (!isRecord(value)) {
    throw invalid(
      'Each entry of "paragraphs" must be an object with a "text" field.'
    );
  }
  return {
    text: documentText(value, "text"),
    ...(value.heading === undefined || value.heading === null
      ? {}
      : { heading: headingLevel(value.heading) }),
    ...(value.align === undefined || value.align === null
      ? {}
      : { align: alignment(value.align) }),
  };
}

function parseQuote(value: Record<string, unknown>) {
  const find = documentText(value, "find");
  if (!find) {
    throw invalid(
      '"find" must quote the text to replace. To fill an empty paragraph use setText.'
    );
  }
  const occurrence = value.occurrence;
  if (
    occurrence !== undefined &&
    occurrence !== null &&
    (typeof occurrence !== "number" || !Number.isInteger(occurrence) || occurrence < 1)
  ) {
    throw invalid('"occurrence" must be a whole number, starting at 1.');
  }
  return {
    block: blockId(value, "block", true),
    find,
    ...(typeof occurrence === "number" ? { occurrence } : {}),
  };
}

/** Checks an op that may have come straight from a model. */
function parseOp(value: unknown): DocxOp {
  if (!isRecord(value)) {
    throw invalid('Each edit must be an object with an "op" field.');
  }
  switch (value.op) {
    case "insertAtOffset": {
      if (
        !Number.isSafeInteger(value.offset) ||
        (value.offset as number) < 0 ||
        typeof value.expectedText !== "string"
      ) {
        throw invalid("The insertion needs a valid text position.");
      }
      if ((value.text != null) === (value.paragraphs != null))
        throw invalid("Supply either text or paragraphs.");
      const target = {
        block: blockId(value, "block", true),
        expectedText: value.expectedText,
        offset: value.offset as number,
      };
      if (value.text != null)
        return { op: "insertAtOffset", ...target, text: documentText(value, "text") };
      if (!Array.isArray(value.paragraphs) || !value.paragraphs.length)
        throw invalid("Supply at least one paragraph.");
      if (
        value.ids != null &&
        (!Array.isArray(value.ids) || value.ids.some((id) => typeof id !== "string" || !id))
      )
        throw invalid("Invalid insertion ids.");
      return {
        op: "insertAtOffset",
        ...target,
        paragraphs: value.paragraphs.map(newParagraphSpec),
        ...(Array.isArray(value.ids) ? { ids: value.ids as string[] } : {}),
      };
    }
    case "addComment":
    case "formatText": {
      if (value.occurrence !== undefined && value.find === undefined)
        throw invalid('"occurrence" requires "find".');
      const target =
        value.find === undefined
          ? { block: blockId(value, "block", true) }
          : parseQuote(value);
      if (value.op === "formatText")
        return { op: value.op, ...target, style: textStyle.parse(value.style, invalid) };
      const text = documentText(value, "text");
      if (!text.trim()) throw invalid("Give the comment text.");
      return {
        op: value.op,
        ...target,
        text,
        ...(value.author === undefined ? {} : { author: documentText(value, "author") }),
      };
    }
    case "formatTableCells": {
      const { range, backgroundColor } = value;
      if (typeof range !== "string" || !range)
        throw invalid('Specify a cell range or "all" for the whole table.');
      if (typeof backgroundColor !== "string" ||
          (backgroundColor !== "none" && !/^#[\da-f]{6}$/i.test(backgroundColor)))
        throw invalid('Use a #RRGGBB backgroundColor or "none" to clear cell shading.');
      return { op: value.op, block: blockId(value, "block", true), range, backgroundColor };
    }
    case "insertTable":
    case "editTable": {
      const ids = value.ids;
      if (
        ids !== undefined &&
        (!Array.isArray(ids) ||
          ids.some((id) => typeof id !== "string" || !id) ||
          new Set(ids).size !== ids.length)
      )
        throw invalid("Supply distinct block ids.");
      const pinned = ids ? { ids: ids as string[] } : {};
      const cell = (text: unknown) => documentText({ text }, "text");
      if (value.op === "insertTable") {
        const before = blockId(value, "before", false);
        const after = blockId(value, "after", false);
        if (before && after) throw invalid('Give either "before" or "after".');
        const rows = value.rows;
        const columns = Array.isArray(rows) && Array.isArray(rows[0]) ? rows[0].length : 0;
        if (
          !Array.isArray(rows) ||
          !columns ||
          columns > 63 ||
          rows.length > 32767 ||
          rows.some((r) => !Array.isArray(r) || r.length !== columns)
        )
          throw invalid("Supply a rectangular array of rows with 1 to 63 text cells each.");
        return { op: value.op, before, after, rows: rows.map((r) => r.map(cell)), ...pinned };
      }
      const { action, index, values } = value;
      if (
        action !== "insertRow" &&
        action !== "deleteRow" &&
        action !== "insertColumn" &&
        action !== "deleteColumn"
      )
        throw invalid("Choose insertRow, deleteRow, insertColumn or deleteColumn.");
      if (typeof index !== "number" || !Number.isSafeInteger(index) || index < 1)
        throw invalid("The row or column index starts at 1.");
      if (values !== undefined && (!Array.isArray(values) || action.startsWith("delete")))
        throw invalid("Supply values only when inserting a row or column.");
      return {
        op: value.op,
        block: blockId(value, "block", true),
        action,
        index,
        ...(values ? { values: values.map(cell) } : {}),
        ...pinned,
      };
    }
    case "replaceText":
      return { op: value.op, ...parseQuote(value), replace: documentText(value, "replace") };
    case "splitParagraph": {
      const { ids } = value;
      if (
        ids !== undefined &&
        (!Array.isArray(ids) || ids.length !== 1 || typeof ids[0] !== "string" || !ids[0])
      )
        throw invalid("Expected one continuation id.");
      return { op: value.op, ...parseQuote(value), ...(ids ? { ids } : {}) };
    }
    case "joinParagraphs":
      return {
        op: value.op,
        block: blockId(value, "block", true),
        next: blockId(value, "next", true),
        ...(value.text === undefined ? {} : { text: documentText(value, "text") }),
      };
    case "setText":
      return {
        op: "setText",
        block: blockId(value, "block", true),
        text: documentText(value, "text"),
      };
    case "insertParagraphs": {
      const after = blockId(value, "after", false);
      const before = blockId(value, "before", false);
      if (after !== undefined && before !== undefined) {
        throw invalid('Give "after" or "before", not both.');
      }
      if (!Array.isArray(value.paragraphs) || value.paragraphs.length === 0) {
        throw invalid('"paragraphs" must list at least one paragraph.');
      }
      const paragraphs = value.paragraphs.map(newParagraphSpec);
      const ids = value.ids;
      if (
        ids !== undefined &&
        (!Array.isArray(ids) ||
          ids.length !== paragraphs.length ||
          new Set(ids).size !== ids.length ||
          ids.some((id) => typeof id !== "string" || id.length === 0))
      ) {
        throw invalid('"ids" must give one distinct id for each paragraph.');
      }
      return {
        op: "insertParagraphs",
        ...(after === undefined ? {} : { after }),
        ...(before === undefined ? {} : { before }),
        paragraphs,
        ...(ids === undefined ? {} : { ids: ids as string[] }),
      };
    }
    case "deleteBlock":
      return { op: "deleteBlock", block: blockId(value, "block", true) };
    case "setParagraphStyle": {
      const hasHeading = value.heading !== undefined;
      const hasAlign = value.align !== undefined;
      const layout =
        value.layout === undefined ? undefined : paragraphLayout.parse(value.layout, invalid);
      if (!hasHeading && !hasAlign && !layout)
        throw invalid('Give "heading", "align" or "layout".');
      if (layout?.level !== undefined && (!layout.list || layout.list === "none"))
        throw invalid("Give a list type with its level.");
      return {
        op: "setParagraphStyle",
        ...(layout ? { layout } : {}),
        block: blockId(value, "block", true),
        ...(hasHeading
          ? {
              heading: value.heading === null ? null : headingLevel(value.heading),
            }
          : {}),
        ...(hasAlign ? { align: value.align === null ? null : alignment(value.align) } : {}),
      };
    }
    default:
      throw invalid(
        `Unknown op ${JSON.stringify(value.op)}. Use one of ${OP_NAMES.join(", ")}.`
      );
  }
}

function requireBlock(index: DocxBlockIndex, ref: DocxBlockId): DocxBlockEntry {
  const entry = findDocxBlock(index, ref);
  if (!entry) {
    throw new OpFailure(
      "block_not_found",
      isStaleDocxBlockId(index, ref)
        ? `No block has the id ${JSON.stringify(ref)}. It was given out for an earlier copy of this document, and ids do not carry over from one copy to the next. Read the document again and use the ids from that read.`
        : `No block has the id ${JSON.stringify(ref)}. Ids come from the read and find tools. Only blocks in the document body can be edited, and a deleted block's id is gone.`,
      { block: ref }
    );
  }
  return entry;
}

function requireParagraph(
  index: DocxBlockIndex,
  ref: DocxBlockId
): DocxBlockEntry & { node: ParagraphNode } {
  const entry = requireBlock(index, ref);
  if (entry.node.type !== "paragraph") {
    throw new OpFailure(
      "unsupported_target",
      `${shortDocxBlockId(index, entry.id)} is a table. Name a paragraph inside one of its cells; the read tool lists them.`,
      { block: entry.id }
    );
  }
  return entry as DocxBlockEntry & { node: ParagraphNode };
}

function refuseLoss(
  kinds: readonly DocxProtectedKind[],
  options: DocxApplyOpsOptions,
  index: DocxBlockIndex,
  entry: DocxBlockEntry
): void {
  const blocked = withoutAllowed(kinds, options.allowLoss);
  if (blocked.length === 0) {
    return;
  }
  throw new OpFailure(
    "protected_content",
    `Changing ${shortDocxBlockId(index, entry.id)} would remove ${describeProtectedKinds(blocked)} from the document, so the edit was refused. Leave this block as it is, and tell the user it was not changed and why.`,
    { block: entry.id, protected: blocked }
  );
}

function unchanged(op: DocxOp["op"], model: DocModel): Step {
  return { model, result: { op, changed: [], created: [], removed: [] } };
}

function editText(
  model: DocModel,
  index: DocxBlockIndex,
  entry: DocxBlockEntry & { node: ParagraphNode },
  op: "replaceText" | "setText" | "insertAtOffset",
  nextText: string,
  range: { start: number; end: number } | undefined,
  options: DocxApplyOpsOptions,
  preserveTextRevisions = true
): Step {
  const paragraph = entry.node;
  const name = shortDocxBlockId(index, entry.id);
  if (nextText === paragraphText(paragraph)) {
    return unchanged(op, model);
  }

  const anchors = anchoredChildren(paragraph);
  if (anchors.length > 0 && !range) {
    throw new OpFailure(
      "unsupported_target",
      `${name} holds ${anchors[0]!.kind === "image" ? "an image" : `a ${anchors[0]!.kind}`}, and setText would have to guess where it goes. Use replaceText on the text around it.`,
      { block: entry.id }
    );
  }
  for (const anchor of anchors) {
    const crosses =
      range !== undefined &&
      (anchor.length === 0
        ? range.start < anchor.offset && anchor.offset < range.end
        : range.start < anchor.offset + anchor.length &&
          anchor.offset < range.end);
    if (crosses) {
      throw new OpFailure(
        "unsupported_target",
        `The quoted text in ${name} runs across ${anchor.kind === "image" ? "an image" : `a ${anchor.kind}`}. Quote only the text on one side of it.`,
        { block: entry.id }
      );
    }
  }

  const textOptions = { preserveTextRevisions, inheritReplacedRun: true };
  const next = entry.cellPath
    ? updateTableCellParagraphTextRecursive(
        model,
        entry.bodyIndex,
        entry.cellPath.rowIndex,
        entry.cellPath.cellIndex,
        entry.cellPath.paragraphIndex,
        nextText,
        textOptions
      )
    : updateParagraphText(model, entry.bodyIndex, nextText, textOptions);
  if (next === model) {
    // The edit functions hand back the same model when they refuse to touch a
    // paragraph whose text Word computes. No setting overrides that.
    throw new OpFailure(
      "protected_content",
      `${name} holds ${describeProtectedKinds(["field"])}, whose text Word works out itself, so the edit was refused. Leave this block as it is, and tell the user it was not changed and why.`,
      { block: entry.id, protected: ["field"] }
    );
  }

  const bodyNode = next.nodes[entry.bodyIndex];
  const edited = entry.cellPath
    ? paragraphAtCellPath(next, entry.bodyIndex, entry.cellPath)
    : bodyNode?.type === "paragraph"
      ? bodyNode
      : undefined;
  if (
    !edited ||
    paragraphText(edited) !== nextText ||
    anchoredChildren(edited).length !== anchors.length
  ) {
    throw new OpFailure(
      "unsupported_target",
      `${name} could not be changed without disturbing an image, field or note reference in it. Leave this block as it is, and tell the user it was not changed and why.`,
      { block: entry.id }
    );
  }

  const lost: DocxProtectedKind[] = [];
  const rewritten: DocxBlockId[] = [];
  if (preserveTextRevisions && edited.sourceXml && paragraph.sourceXml?.includes("<w:ins")) {
    const all = pendingTextInsertions(paragraph);
    const affected = all.filter(item => !edited.sourceXml!.includes(item.xml));
    if (affected.length) {
      if (!withoutAllowed(["trackedChange"], options.allowLoss).length) {
        return editText(model, index, entry, op, nextText, range, options, false);
      }
      const insertions = affected.flatMap(({ id, author, text }) =>
        id && all.filter(item => item.id === id).length === 1 ? [{ id, author, text }] : []
      );
      throw new OpFailure(
        "protected_content",
        `Changing ${name} would remove tracked changes from the document. This edit overlaps a pending insertion. Leave the original block intact and tell the user which edit needs review.`,
        {
          block: entry.id,
          protected: ["trackedChange"],
          insertions: insertions.length === affected.length ? insertions : undefined,
          replacement: { before: paragraphText(paragraph), after: nextText },
        }
      );
    }
  }
  if (paragraph.sourceXml && !edited.sourceXml) {
    lost.push(...protectedKindsInParagraph(paragraph));
    rewritten.push(entry.id);
  }
  const tableBefore = model.nodes[entry.bodyIndex];
  if (
    entry.cellPath &&
    tableBefore?.type === "table" &&
    bodyNode?.type === "table" &&
    tableBefore.sourceXml &&
    !bodyNode.sourceXml
  ) {
    lost.push(...protectedKindsInTableFrame(tableBefore));
    if (tableBefore.blockId) {
      rewritten.push(tableBefore.blockId);
    }
  }
  refuseLoss(lost, options, index, entry);

  return {
    model: next,
    result: { op, changed: [entry.id], created: [], removed: [] },
    rewritten,
  };
}

function quoteTarget(
  model: DocModel,
  op: { block: string; find?: string; occurrence?: number },
  index = indexDocxBlocks(model)
) {
  const entry = requireParagraph(index, op.block);
  const name = shortDocxBlockId(index, entry.id);
  const text = paragraphText(entry.node);
  if (op.find === undefined)
    return { index, entry, text, located: { start: 0, end: text.length } };
  const located = locateQuote(text, op.find, op.occurrence);
  if (!located.ok) {
    if (located.code === "text_ambiguous") {
      throw new OpFailure(
        "text_ambiguous",
        `The text ${quoted(op.find)} occurs ${
          located.count
        } times in ${name}. Quote more of the text around it so that it matches once, or pass "occurrence" (1 to ${
          located.count
        }).`,
        { block: entry.id }
      );
    }
    throw new OpFailure(
      "text_not_found",
      located.count > 0
        ? `The text ${quoted(op.find)} occurs only ${located.count} time${
            located.count === 1 ? "" : "s"
          } in ${name}, so there is no occurrence ${op.occurrence}.`
        : `The text ${quoted(op.find)} is not in ${name}, whose text is now ${quoted(
            text
          )}. Quote from that.`,
      { block: entry.id }
    );
  }
  return { index, entry, text, located };
}

function replaceText(
  model: DocModel,
  op: Extract<DocxOp, { op: "replaceText" }>,
  options: DocxApplyOpsOptions,
  blocks: DocxBlockIndex
): Step {
  const { index, entry, text, located } = quoteTarget(model, op, blocks);
  return editText(
    model,
    index,
    entry,
    "replaceText",
    text.slice(0, located.start) + op.replace + text.slice(located.end),
    located,
    options
  );
}

function setText(
  model: DocModel,
  op: Extract<DocxOp, { op: "setText" }>,
  options: DocxApplyOpsOptions,
  index: DocxBlockIndex
): Step {
  const entry = requireParagraph(index, op.block);
  return editText(model, index, entry, "setText", op.text, undefined, options);
}

/** Host-only decision on a specific, unchanged insertion. Never a model tool. */
export function acceptDocxTextInsertion(
  model: DocModel,
  block: DocxBlockId,
  expected: { id: string; author?: string; text: string }
): DocModel | undefined {
  const entry = findDocxBlock(indexDocxBlocks(model), block);
  if (entry?.node.type !== "paragraph" || !entry.node.sourceXml) return;
  const paragraph = entry.node;
  const matches = pendingTextInsertions(paragraph).filter(item => item.id === expected.id);
  const match = matches[0];
  if (!match || matches.length !== 1 || match.author !== expected.author || match.text !== expected.text) return;
  const xml = paragraph.sourceXml!;
  const { start, openEnd, closeStart, end } = match.element;
  const updated = { ...paragraph, sourceXml: xml.slice(0, start) + xml.slice(openEnd, closeStart) + xml.slice(end) };
  if (entry.cellPath) {
    const { rowIndex, cellIndex } = entry.cellPath;
    const next = replaceTableCellParagraph(model, entry.bodyIndex, rowIndex, cellIndex, paragraph, updated);
    if (next === model || !next.nodes[entry.bodyIndex]?.sourceXml) return;
    return next;
  }
  const nodes = model.nodes.slice();
  nodes[entry.bodyIndex] = updated;
  return { ...model, nodes };
}

function clonePlain<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

/** The paragraph's own text: not note marks, not what a field shows. */
function textRuns(paragraph: ParagraphNode): TextRunNode[] {
  return paragraph.children.filter(
    (child): child is TextRunNode =>
      child.type === "text" &&
      !child.noteReference &&
      child.fieldInstruction === undefined
  );
}

/** The formatting every piece of text in the paragraph has in common. */
function sharedRunStyle(paragraph: ParagraphNode): TextStyle | undefined {
  const runs = textRuns(paragraph);
  const written = runs.some((run) => run.text)
    ? runs.filter((run) => run.text)
    : runs;
  const first = written[0]?.style as Record<string, unknown> | undefined;
  if (!first) {
    return undefined;
  }
  const shared: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(first)) {
    const encoded = JSON.stringify(value);
    const everywhere = written.every(
      (run) =>
        JSON.stringify((run.style as Record<string, unknown> | undefined)?.[key]) ===
        encoded
    );
    if (value !== undefined && everywhere) {
      shared[key] = clonePlain(value);
    }
  }
  return Object.keys(shared).length > 0 ? (shared as TextStyle) : undefined;
}

function styleDefinition(model: DocModel, styleId: string | undefined) {
  return styleId === undefined
    ? undefined
    : model.metadata.paragraphStyles.find((style) => style.id === styleId);
}

/** Imported paragraph styles can omit spacing inherited from document defaults. */
function bodySpacing(model: DocModel) {
  const id = model.metadata.defaultParagraphStyleId;
  const plain = model.nodes.find(node => node.type === "paragraph" &&
    node.style?.styleId === id && node.style?.spacing && !node.style.numbering &&
    node.sourceXml && !/<w:spacing\b/.test(node.sourceXml));
  return plain?.type === "paragraph" ? plain.style?.spacing : styleDefinition(model, id)?.spacing;
}

function headingStyle(
  model: DocModel,
  paragraph: ParagraphNode | undefined,
  heading: HeadingLevel | undefined,
  spacing: ParagraphStyle["spacing"]
): ParagraphStyle {
  const current = paragraph?.style;
  const styleId = heading
    ? `Heading${heading}`
    : model.metadata.defaultParagraphStyleId;
  const definition = styleDefinition(model, styleId);
  const style: ParagraphStyle = {
    ...(current ?? {}),
    headingLevel: heading,
    styleId,
    styleName:
      definition?.name ??
      (heading ? `Heading ${heading}` : current?.styleName),
  };
  if (definition) {
    const xml = paragraph?.sourceXml;
    if ((spacing || definition.spacing) && !xml?.includes("<w:spacing")) {
      style.spacing = { ...spacing, ...definition.spacing };
    }
    for (const key of ["keepNext", "keepLines", "widowControl", "pageBreakBefore"] as const) {
      if (!xml?.includes("<w:" + key) && (definition[key] !== undefined || current?.[key] !== undefined)) {
        style[key] = definition[key];
      }
    }
  }
  return style;
}

/** How most of the body's text is set: what a heading stands out from. */
interface BodyLook {
  size: number | undefined;
  bold: boolean;
  underline: boolean;
  caps: boolean;
}

// A heading is short. A line set apart from the text around it that is longer
// than this is something else: a notice, a quotation, a disclaimer.
const HEADING_MAX_CHARS = 100;
// How much of a line has to be set apart for the line to count as set apart.
// Most of it, so that a heading whose full stop is not in bold still counts.
const HEADING_SHARE = 0.8;

function visibleLength(text: string): number {
  return text.replace(/\s/g, "").length;
}

function isListItem(paragraph: ParagraphNode): boolean {
  return (paragraph.style?.numbering?.numId ?? 0) !== 0;
}

function bodyLook(model: DocModel): BodyLook {
  const sizes = new Map<number, number>();
  let total = 0;
  let bold = 0;
  let underline = 0;
  let caps = 0;
  for (const node of model.nodes) {
    if (node.type !== "paragraph" || node.style?.headingLevel) {
      continue;
    }
    for (const run of textRuns(node)) {
      const length = visibleLength(run.text);
      const style = run.style;
      total += length;
      bold += style?.bold ? length : 0;
      underline += style?.underline ? length : 0;
      caps += style?.allCaps || style?.smallCaps ? length : 0;
      if (length > 0 && style?.fontSizePt !== undefined) {
        sizes.set(style.fontSizePt, (sizes.get(style.fontSizePt) ?? 0) + length);
      }
    }
  }
  let size: number | undefined;
  let most = 0;
  for (const [candidate, count] of sizes) {
    if (count > most) {
      size = candidate;
      most = count;
    }
  }
  return {
    size,
    bold: bold * 2 > total,
    underline: underline * 2 > total,
    caps: caps * 2 > total,
  };
}

/**
 * Whether a paragraph without a heading style is set out as a heading all the
 * same: one short line, most of it in bold, underlined, in capitals or in
 * larger type, where most of the document's text is not. Real documents are
 * full of these. A list item never counts: its look is what a new item in the
 * list should have.
 */
function looksLikeHeading(paragraph: ParagraphNode, body: BodyLook): boolean {
  if (paragraph.style?.headingLevel || isListItem(paragraph)) {
    return false;
  }
  const text = paragraphText(paragraph).trim();
  if (
    text.length === 0 ||
    text.length > HEADING_MAX_CHARS ||
    text.includes("\n")
  ) {
    return false;
  }
  let total = 0;
  let bold = 0;
  let underline = 0;
  let caps = 0;
  let larger = 0;
  for (const run of textRuns(paragraph)) {
    const length = visibleLength(run.text);
    const style = run.style;
    total += length;
    bold += style?.bold ? length : 0;
    underline += style?.underline ? length : 0;
    caps += style?.allCaps || style?.smallCaps ? length : 0;
    larger +=
      body.size !== undefined &&
      style?.fontSizePt !== undefined &&
      style.fontSizePt > body.size
        ? length
        : 0;
  }
  const most = (count: number): boolean =>
    total > 0 && count >= total * HEADING_SHARE;
  return (
    (most(bold) && !body.bold) ||
    (most(underline) && !body.underline) ||
    (most(caps) && !body.caps) ||
    most(larger)
  );
}

/**
 * Whether a new paragraph may take after this block: it is a paragraph of
 * body text, and pressing Enter at its end would not switch to another style,
 * as it does after a title.
 */
function passesLookOn(
  model: DocModel,
  paragraph: ParagraphNode,
  body: () => BodyLook
): boolean {
  if (paragraph.style?.headingLevel) {
    return false;
  }
  const styleId = paragraph.style?.styleId;
  const next = styleDefinition(model, styleId)?.nextStyleId;
  if (next !== undefined && next !== styleId) {
    return false;
  }
  return !looksLikeHeading(paragraph, body());
}

/** A paragraph to copy, or else the paragraph style to start from. */
type NewParagraphLook =
  | { paragraph: ParagraphNode }
  | { styleId: string | undefined };

/**
 * What new paragraphs placed next to `named` take after. `across` is the
 * block on their other side, and `after` says whether they follow `named`.
 *
 * By default a new paragraph is formatted the way pressing Enter at the end
 * of `named` would format it: same paragraph style, list and indent, and the
 * formatting its text has throughout. A heading does not pass its look on,
 * nor does a line set out as one, a paragraph whose style hands over to
 * another at Enter, or a table. The new paragraphs are body text, and the
 * body text on their other side shows how body text is set here; failing
 * that, they get the style Enter would switch to, or the normal style.
 */
function newParagraphLook(
  model: DocModel,
  named: DocNode | undefined,
  across: DocNode | undefined,
  after: boolean
): NewParagraphLook {
  let look: BodyLook | undefined;
  const body = (): BodyLook => (look ??= bodyLook(model));
  if (named?.type === "paragraph" && passesLookOn(model, named, body)) {
    return { paragraph: named };
  }
  if (
    across?.type === "paragraph" &&
    !isListItem(across) &&
    paragraphText(across).trim().length > 0 &&
    passesLookOn(model, across, body)
  ) {
    return { paragraph: across };
  }
  const next =
    after && named?.type === "paragraph"
      ? styleDefinition(model, named.style?.styleId)?.nextStyleId
      : undefined;
  return {
    styleId:
      next !== undefined && !styleDefinition(model, next)?.headingLevel
        ? next
        : model.metadata.defaultParagraphStyleId,
  };
}

function newParagraph(
  model: DocModel,
  look: NewParagraphLook,
  spec: DocxNewParagraph,
  id: DocxBlockId,
  spacing: ParagraphStyle["spacing"]
): ParagraphNode {
  let style: ParagraphStyle | undefined;
  let runStyle: TextStyle | undefined;
  if (spec.heading) {
    style = headingStyle(model, undefined, spec.heading, spacing);
    runStyle = styleDefinition(model, style.styleId)?.runStyle;
  } else if ("paragraph" in look) {
    style = look.paragraph.style ? clonePlain(look.paragraph.style) : undefined;
    runStyle = sharedRunStyle(look.paragraph);
  } else {
    const definition = styleDefinition(model, look.styleId);
    // A paragraph with no style named is in the normal style.
    if (
      look.styleId !== undefined &&
      look.styleId !== model.metadata.defaultParagraphStyleId
    ) {
      style = {
        styleId: look.styleId,
        ...(definition ? { styleName: definition.name } : {}),
      };
    }
    if (spacing || definition?.spacing) {
      style = { ...style, spacing: { ...spacing, ...definition?.spacing } };
    }
    runStyle = definition?.runStyle;
  }
  if (spec.align) {
    style = { ...(style ?? {}), align: spec.align };
  }
  return {
    type: "paragraph",
    blockId: id,
    children: [
      {
        type: "text",
        text: spec.text,
        ...(runStyle ? { style: clonePlain(runStyle) } : {}),
      },
    ],
    ...(style ? { style } : {}),
  };
}

/**
 * Sections are recorded by the index of their first block. A section that
 * starts exactly where blocks are added keeps its start, so the new blocks
 * join it: that is where they land in the saved file too, after the previous
 * section's closing paragraph.
 */
function shiftSections(
  model: DocModel,
  position: number,
  delta: number
): DocumentSection[] | undefined {
  const sections = model.metadata.sections;
  if (!sections?.some((section) => section.startNodeIndex > position)) {
    return sections;
  }
  return sections.map((section) =>
    section.startNodeIndex > position
      ? { ...section, startNodeIndex: section.startNodeIndex + delta }
      : section
  );
}

function withBody(
  model: DocModel,
  nodes: DocNode[],
  sections: DocumentSection[] | undefined
): DocModel {
  return sections === model.metadata.sections
    ? { ...model, nodes }
    : { ...model, nodes, metadata: { ...model.metadata, sections } };
}

function requireBodyBlock(
  index: DocxBlockIndex,
  ref: DocxBlockId,
  refusal: string
): DocxBlockEntry {
  const entry = requireBlock(index, ref);
  if (entry.depth > 0) {
    throw new OpFailure(
      "unsupported_target",
      `${shortDocxBlockId(index, entry.id)} is inside a table. ${refusal}`,
      { block: entry.id }
    );
  }
  return entry;
}

function insertParagraphs(
  model: DocModel,
  op: Extract<DocxOp, { op: "insertParagraphs" }>,
  spacing = bodySpacing(model)
): Step {
  const index = indexDocxBlocks(model);
  const anchorRef = op.after ?? op.before;
  const anchor =
    anchorRef === undefined
      ? undefined
      : requireBodyBlock(
          index,
          anchorRef,
          "Paragraphs cannot be added inside table cells yet."
        );
  const position = !anchor
    ? model.nodes.length
    : op.after !== undefined
      ? anchor.bodyIndex + 1
      : anchor.bodyIndex;
  // With no block named, the paragraphs go after the last one.
  const look = newParagraphLook(
    model,
    anchor?.node ?? model.nodes[model.nodes.length - 1],
    anchor && model.nodes[op.after !== undefined ? position : position - 1],
    op.before === undefined
  );

  const taken = op.ids?.find(
    (id, at) => findDocxBlock(index, id) || op.ids!.indexOf(id) !== at
  );
  if (taken !== undefined) {
    throw invalid(`The id ${JSON.stringify(taken)} already names a block.`);
  }
  // A document rebuilt from a stored list of edits holds ids this process has
  // not counted past yet, so a new id is checked against the ones in use.
  const used = new Set<DocxBlockId>(op.ids);
  const freshId = (): DocxBlockId => {
    let id = allocateBlockId();
    while (index.byId.has(id) || used.has(id)) {
      id = allocateBlockId();
    }
    used.add(id);
    return id;
  };
  const created = op.paragraphs.map((spec, at) =>
    newParagraph(model, look, spec, op.ids?.[at] ?? freshId(), spacing)
  );

  const nodes = [
    ...model.nodes.slice(0, position),
    ...created,
    ...model.nodes.slice(position),
  ];
  return {
    model: withBody(model, nodes, shiftSections(model, position, created.length)),
    result: {
      op: "insertParagraphs",
      changed: [],
      created: created.map((paragraph) => paragraph.blockId!),
      removed: [],
    },
    bodyEdit: { index: position, inserted: created.length, removed: 0 },
  };
}

function insertAtOffset(model: DocModel, op: Extract<DocxOp, { op: "insertAtOffset" }>, options: DocxApplyOpsOptions): Step {
  const index = indexDocxBlocks(model);
  const entry = requireParagraph(index, op.block);
  const p = entry.node;
  const text = paragraphText(p);
  if (text !== op.expectedText || op.offset > text.length) {
    throw invalid("The paragraph at the page boundary has changed. Read the page again.");
  }
  if (op.text !== undefined) {
    return editText(model, index, entry, op.op, text.slice(0, op.offset) + op.text + text.slice(op.offset),
      { start: op.offset, end: op.offset }, options);
  }
  const paragraphs = op.paragraphs!;
  if (op.ids && (op.ids.length !== paragraphs.length + Number(op.offset > 0 && op.offset < text.length) ||
      new Set(op.ids).size !== op.ids.length || op.ids.some(id => findDocxBlock(index, id)))) {
    throw invalid("Insertion ids must be distinct, unused, and match the paragraphs being created.");
  }
  const split = op.offset > 0 && op.offset < text.length;
  const insert = insertParagraphs(model, { op: "insertParagraphs", paragraphs,
    ...(op.offset === 0 ? { before: op.block } : { after: op.block }),
    ...(op.ids ? { ids: op.ids.slice(0, paragraphs.length) } : {}) });
  insert.result.op = op.op;
  const nodes = [...insert.model.nodes];
  const firstInserted = entry.bodyIndex + (op.offset === 0 ? 0 : 1);
  const transferBreak = op.offset === 0 && p.style?.pageBreakBefore === true;
  for (let i = 0; i < paragraphs.length; i++) {
    const inserted = nodes[firstInserted + i] as ParagraphNode;
    if (inserted.style?.pageBreakBefore || (transferBreak && i === 0)) {
      nodes[firstInserted + i] = { ...inserted, style: { ...inserted.style, pageBreakBefore: transferBreak && i === 0 } };
    }
  }
  if (!split) {
    if (transferBreak) {
      nodes[firstInserted + paragraphs.length] = { ...p, style: { ...p.style, pageBreakBefore: false },
        sourceXml: p.sourceXml?.replace(/<w:pageBreakBefore\b[^>]*\/>/g, '<w:pageBreakBefore w:val="0"/>') };
      insert.result.changed.push(entry.id);
    }
    return { ...insert, model: { ...insert.model, nodes } };
  }
  const protectedKinds = protectedKindsInParagraph(p);
  const splitXml = p.sourceXml && protectedKinds.every(kind => kind === "pageBreak")
    ? splitParagraphSource(p.sourceXml, text, op.offset) : undefined;
  refuseLoss(protectedKinds.filter(kind => !(splitXml && kind === "pageBreak")), options, index, entry);
  const suffixId = op.ids?.[paragraphs.length] ?? allocateBlockId();
  if (index.byId.has(suffixId) || insert.result.created.includes(suffixId)) throw invalid("The continuation id already exists.");
  const { beforeChildren, afterChildren } = splitParagraphChildrenAtTextOffsets(p, text, op.offset, op.offset);
  const base = { ...p, sourceXml: undefined, sourceTextPatch: undefined, sourceRunProvenance: undefined };
  nodes[entry.bodyIndex] = { ...base, sourceXml: splitXml ? splitXml.before : undefined, children: beforeChildren };
  const suffix = { ...base, sourceXml: splitXml ? splitXml.after : undefined, blockId: suffixId, children: afterChildren };
  if (suffix.style?.pageBreakBefore) suffix.style = { ...suffix.style, pageBreakBefore: false };
  nodes.splice(entry.bodyIndex + 1 + paragraphs.length, 0, suffix);
  return {
    model: withBody(model, nodes, shiftSections(model, entry.bodyIndex + 1, paragraphs.length + 1)),
    result: { op: op.op, changed: [entry.id], created: [...insert.result.created, suffixId], removed: [] },
    rewritten: [entry.id],
    bodyEdit: { index: entry.bodyIndex + 1, inserted: paragraphs.length + 1, removed: 0 },
  };
}

function deleteBlock(
  model: DocModel,
  op: Extract<DocxOp, { op: "deleteBlock" }>,
  options: DocxApplyOpsOptions
): Step {
  const index = indexDocxBlocks(model);
  const entry = requireBodyBlock(
    index,
    op.block,
    "Blocks inside tables cannot be deleted yet; to empty a paragraph, set its text to an empty string."
  );
  const name = shortDocxBlockId(index, entry.id);
  const position = entry.bodyIndex;
  const lastSectionStart = Math.max(
    0,
    ...(model.metadata.sections ?? []).map((section) => section.startNodeIndex)
  );
  const onlyBlock = model.nodes.length === 1;
  if (
    onlyBlock ||
    (position === lastSectionStart && position === model.nodes.length - 1)
  ) {
    throw new OpFailure(
      "unsupported_target",
      `${name} is the only block in the ${onlyBlock ? "document" : "last section"}, which cannot be left empty. Set its text to an empty string instead.`,
      { block: entry.id }
    );
  }

  // Deleting a block is meant to remove what is in it. What must not happen is
  // a side effect somewhere else: sections merging, or a range that reaches
  // into another paragraph being left with one end.
  const sideEffects = openRangeKinds(entry.node.sourceXml);
  if (entry.node.type === "table") {
    sideEffects.push(...protectedTableContents(entry.node));
  } else if (protectedKindsInParagraph(entry.node).includes("trackedChange")) {
    sideEffects.push("trackedChange");
  }
  if (
    entry.node.type === "paragraph" &&
    /<w:sectPr\b/.test(entry.node.sourceXml ?? "")
  ) {
    sideEffects.push("sectionBreak");
  }
  refuseLoss(sideEffects, options, index, entry);

  const nodes = model.nodes.filter((_, at) => at !== position);
  return {
    model: withBody(model, nodes, shiftSections(model, position, -1)),
    result: {
      op: "deleteBlock",
      changed: [],
      created: [],
      removed: [entry.id],
    },
    bodyEdit: { index: position, inserted: 0, removed: 1 },
  };
}

function splitParagraph(
  model: DocModel,
  op: Extract<DocxOp, { op: "splitParagraph" }>,
  options: DocxApplyOpsOptions
): Step {
  const { entry, text, located } = quoteTarget(model, op);
  if (!located.start || entry.depth)
    throw new OpFailure(
      "unsupported_target",
      "Quote the beginning of the second part inside a body paragraph."
    );
  const result = insertAtOffset(
    model,
    {
      op: "insertAtOffset",
      block: entry.id,
      offset: located.start,
      expectedText: text,
      paragraphs: [],
      ids: op.ids,
    },
    options
  );
  result.result.op = op.op;
  return result;
}

function joinParagraphs(
  model: DocModel,
  op: Extract<DocxOp, { op: "joinParagraphs" }>,
  options: DocxApplyOpsOptions
): Step {
  const index = indexDocxBlocks(model);
  const first = requireParagraph(index, op.block);
  const next = requireParagraph(index, op.next);
  if (
    first.depth ||
    next.depth ||
    next.bodyIndex !== first.bodyIndex + 1 ||
    model.metadata.sections?.some((s) => s.startNodeIndex === next.bodyIndex)
  )
    throw new OpFailure(
      "unsupported_target",
      "Join two adjacent body paragraphs in the same section."
    );
  for (const entry of [first, next])
    refuseLoss(protectedKindsInParagraph(entry.node), options, index, entry);
  const nodes = model.nodes.slice();
  const children = first.node.children.slice();
  if (op.text)
    children.push({ type: "text", text: op.text, style: sharedRunStyle(first.node) });
  children.push(...next.node.children);
  nodes.splice(first.bodyIndex, 2, {
    ...first.node,
    children,
    sourceXml: undefined,
    sourceTextPatch: undefined,
    sourceRunProvenance: undefined,
  });
  return {
    model: withBody(model, nodes, shiftSections(model, next.bodyIndex, -1)),
    result: { op: op.op, changed: [first.id], removed: [next.id], created: [] },
    rewritten: first.node.sourceXml ? [first.id] : [],
    bodyEdit: { index: next.bodyIndex, removed: 1, inserted: 0 },
  };
}

function updateFormatting(
  model: DocModel,
  op: Extract<DocxOp, { op: "setParagraphStyle" | "formatText" }>,
  index: DocxBlockIndex,
  entry: DocxBlockEntry & { node: ParagraphNode },
  updates: Pick<Partial<ParagraphNode>, "style" | "children" | "sourceRunProvenance">,
  options: DocxApplyOpsOptions,
  range?: { start: number; end: number }
): Step {
  const rewritten: string[] = [];
  const source = entry.node;
  const updated = { ...source, ...updates };
  let paragraph = formatSource(source, updated, op, range);
  if (!paragraph) {
    refuseLoss(protectedKindsInParagraph(source), options, index, entry);
    if (source.sourceXml) rewritten.push(entry.id);
    paragraph = {
      ...updated,
      sourceXml: undefined,
      sourceTextPatch: undefined,
      sourceRunProvenance: undefined,
    };
  } else if (op.op === "formatText" && op.style.link) {
    const links = new Set(model.metadata.revisionLinks);
    links.add(op.style.link);
    model = { ...model, metadata: { ...model.metadata, revisionLinks: [...links] } };
  }
  if (entry.cellPath) {
    const { rowIndex, cellIndex } = entry.cellPath;
    const next = replaceTableCellParagraph(
      model, entry.bodyIndex, rowIndex, cellIndex, source, paragraph,
      { matchByPosition: true, onDiscardSource: (table) => {
        const lost = protectedKindsInTableFrame(table);
        if (table.reviewRows?.length) lost.push("trackedChange");
        refuseLoss(lost, options, index, entry);
        if (table.sourceXml && table.blockId) rewritten.push(table.blockId);
      } }
    );
    if (next === model) throw new OpFailure("unsupported_target", "Cannot locate the cell paragraph.");
    model = next;
  } else {
    const nodes = model.nodes.slice();
    nodes[entry.bodyIndex] = paragraph;
    model = { ...model, nodes };
  }
  return {
    model,
    result: { op: op.op, changed: [entry.id], created: [], removed: [] },
    rewritten,
  };
}

function formatText(
  model: DocModel,
  op: Extract<DocxOp, { op: "formatText" }>,
  options: DocxApplyOpsOptions
): Step {
  const { index, entry, located } = quoteTarget(model, op);
  const p = entry.node;
  if (
    p.children.some(
      (r) =>
        r.type === "form-field" ||
        (r.type === "text" && (r.fieldInstruction || r.noteReference))
    )
  )
    throw new OpFailure(
      "unsupported_target",
      "Formatting would affect a field or note reference.",
      { block: entry.id }
    );
  if (located.start === located.end)
    throw new OpFailure("unsupported_target", "Add text before formatting it.");
  const children = formatRuns(p, located.start, located.end, op.style);
  if (children === p.children) return unchanged(op.op, model);
  return updateFormatting(model, op, index, entry, { children }, options, located);
}

function addComment(model: DocModel, op: Extract<DocxOp, { op: "addComment" }>): Step {
  const { entry, located } = quoteTarget(model, op);
  const result =
    !entry.depth &&
    createParagraphComment(model, {
      nodeIndex: entry.bodyIndex,
      startOffset: located.start,
      endOffset: located.end,
      text: op.text,
      author: op.author ?? "Assistant",
    });
  if (!result || !result.ok)
    throw new OpFailure(
      "unsupported_target",
      "Comments need a nonempty range in an unannotated body paragraph with simple text runs.",
      { block: entry.id }
    );
  return {
    model: result.model,
    result: { op: op.op, changed: [entry.id], created: [], removed: [] },
  };
}

function tableEdit(
  model: DocModel,
  op: Extract<DocxOp, { op: "insertTable" | "editTable" }>,
  options: DocxApplyOpsOptions
): Step {
  const index = indexDocxBlocks(model);
  const created: string[] = [];
  const removed: string[] = [];
  const used = new Set<string>();
  function id() {
    let id = op.ids?.[created.length];
    if (op.ids && (!id || findDocxBlock(index, id)))
      throw invalid("Missing or duplicate block id.");
    while (!id || index.byId.has(id) || used.has(id)) id = allocateBlockId();
    used.add(id);
    created.push(id);
    return id;
  }
  function cell(text: string, template?: TableNode["rows"][number]["cells"][number]) {
    const p = template?.nodes[0];
    return {
      type: "table-cell" as const,
      style: template?.style,
      nodes: [
        {
          type: "paragraph" as const,
          blockId: id(),
          style: p?.type === "paragraph" ? p.style : undefined,
          children: [
            {
              type: "text" as const,
              text,
              style: p?.type === "paragraph" ? sharedRunStyle(p) : undefined,
            },
          ],
        },
      ],
    };
  }
  const nodes = model.nodes.slice();
  if (op.op === "insertTable") {
    const ref = op.before ?? op.after;
    const position = ref
      ? requireBodyBlock(index, ref, "Use a body block to place a table.").bodyIndex +
        (op.after ? 1 : 0)
      : nodes.length;
    const table: TableNode = {
      type: "table",
      blockId: id(),
      style: {
        layout: "autofit",
        columnWidthsTwips: Array(op.rows[0]!.length).fill(
          Math.floor(8640 / op.rows[0]!.length)
        ),
      },
      rows: op.rows.map((row) => ({ type: "table-row", cells: row.map((v) => cell(v)) })),
    };
    if (op.ids && op.ids.length !== created.length)
      throw invalid("Unexpected table block ids.");
    nodes.splice(position, 0, table);
    return {
      model: withBody(model, nodes, shiftSections(model, position, 1)),
      result: { op: op.op, changed: [], created, removed },
      bodyEdit: { index: position, inserted: 1, removed: 0 },
    };
  }
  const entry = requireBodyBlock(index, op.block, "Only top-level tables can be resized.");
  const table = entry.node;
  if (table.type !== "table")
    throw new OpFailure("unsupported_target", "Give the table id, not a paragraph id.");
  const width = table.rows[0]?.cells.length ?? 0;
  if (
    !width ||
    table.reviewRows?.length ||
    table.style?.collapsedGridColumns?.length ||
    table.rows.some(
      (row) =>
        row.style?.gridAfter ||
        row.style?.gridBefore ||
        row.cells.length !== width ||
        row.cells.some(
          (c) =>
            (c.style?.gridSpan ?? 1) > 1 ||
            (c.style?.rowSpan ?? 1) > 1 ||
            c.style?.vMergeContinuation ||
            !c.nodes.length ||
            c.nodes.some((n) => n.type !== "paragraph" || !n.blockId)
        )
    )
  )
    throw new OpFailure(
      "unsupported_target",
      "Resize requires a rectangular table without merged cells, nested tables or tracked rows.",
      { block: entry.id }
    );
  refuseLoss(protectedKindsInTableFrame(table), options, index, entry);
  const inserting = op.action.startsWith("insert");
  const byRow = op.action.endsWith("Row");
  const at = op.index - 1;
  const size = byRow ? table.rows.length : width;
  if (at >= size + Number(inserting))
    throw invalid("Index outside the table. To append, use the current count plus one.");
  if (!inserting && size === 1)
    throw invalid("A table must keep at least one row and column.");
  if (inserting && size >= (byRow ? 32767 : 63))
    throw invalid("The table cannot grow any larger.");
  if (op.values && op.values.length !== (byRow ? width : table.rows.length))
    throw invalid("Supply one value per new cell or omit values.");
  function remove(c: TableNode["rows"][number]["cells"][number]) {
    for (const p of c.nodes) {
      if (p.type === "paragraph")
        refuseLoss(protectedKindsInParagraph(p), options, index, entry);
      removed.push(p.blockId!);
    }
  }
  const rows = table.rows.slice();
  let style = table.style;
  if (byRow) {
    if (inserting) {
      const template = rows[Math.min(at, size - 1)]!;
      rows.splice(at, 0, {
        type: "table-row",
        cells: template.cells.map((c, i) => cell(op.values?.[i] ?? "", c)),
      });
    } else rows.splice(at, 1)[0]!.cells.forEach(remove);
  } else {
    const widths = style?.columnWidthsTwips?.slice();
    if (widths?.length === width) {
      if (inserting) widths.splice(at, 0, widths[Math.min(at, width - 1)]!);
      else widths.splice(at, 1);
      style = { ...style, columnWidthsTwips: widths };
    }
    rows.forEach((row, i) => {
      const cells = row.cells.slice();
      if (inserting)
        cells.splice(at, 0, cell(op.values?.[i] ?? "", cells[Math.min(at, width - 1)]));
      else remove(cells.splice(at, 1)[0]!);
      rows[i] = { ...row, cells };
    });
  }
  if (op.ids && op.ids.length !== created.length)
    throw invalid("Unexpected table block ids.");
  nodes[entry.bodyIndex] = {
    ...table,
    style,
    rows,
    sourceXml: undefined,
    sourceTextPatches: undefined,
  };
  return {
    model: { ...model, nodes },
    result: { op: op.op, changed: [entry.id], created, removed },
    rewritten: table.sourceXml ? [entry.id] : [],
  };
}

function setParagraphStyle(
  model: DocModel,
  op: Extract<DocxOp, { op: "setParagraphStyle" }>,
  options: DocxApplyOpsOptions,
  spacing: ParagraphStyle["spacing"]
): Step {
  const index = indexDocxBlocks(model);
  const entry = requireParagraph(index, op.block);
  const paragraph = entry.node;
  let style = paragraph.style;
  let inheritedRuns: TextRunNode[] | undefined;
  if (op.heading !== undefined) {
    const heading = op.heading ?? undefined;
    if (style?.headingLevel !== heading) {
      style = headingStyle(model, paragraph, heading, spacing);
      const definition = styleDefinition(model, style.styleId);
      if (definition && paragraph.sourceXml && !/<w:rPr\b/.test(paragraph.sourceXml) &&
          paragraph.children.every((child): child is TextRunNode =>
            child.type === "text" && !child.link && !child.noteReference)) {
        const inherited = { ...paragraph.sourceParagraphMarkFormatting?.defaultStyle, ...definition.runStyle };
        inheritedRuns = paragraph.children.map(child => ({ ...child, style: clonePlain(inherited) }));
      }
    }
  }
  if (op.align !== undefined) {
    const align = op.align ?? undefined;
    if (style?.align !== align) {
      style = { ...(style ?? {}), align };
    }
  }
  if (op.layout) ({ model, style } = changeLayout(model, style ?? {}, op.layout));
  if (style === paragraph.style || JSON.stringify(style) === JSON.stringify(paragraph.style))
    return unchanged(op.op, model);
  return updateFormatting(model, op, index, entry, {
    style,
    ...(inheritedRuns && { children: inheritedRuns, sourceRunProvenance: provenanceOf(inheritedRuns) }),
  }, options);
}

function runOp(
  model: DocModel,
  op: DocxOp,
  options: DocxApplyOpsOptions,
  batch: { spacing?: ParagraphStyle["spacing"]; textIndex?: DocxBlockIndex }
): Step {
  if (op.op === "replaceText" || op.op === "setText") {
    // Text edits keep body positions stable. A cell edit may replace a whole
    // table and invalidate the entries for its other paragraphs.
    const index = batch.textIndex ??= indexDocxBlocks(model);
    const step = op.op === "replaceText"
      ? replaceText(model, op, options, index)
      : setText(model, op, options, index);
    if (step.model !== model) {
      const entry = findDocxBlock(index, op.block);
      if (entry?.depth === 0) entry.node = step.model.nodes[entry.bodyIndex]!;
      else batch.textIndex = undefined;
    }
    return step;
  }
  batch.textIndex = undefined;
  switch (op.op) {
    case "formatTableCells": {
      const index = indexDocxBlocks(model);
      const entry = requireBlock(index, op.block);
      const unsupported = (message: string) =>
        new OpFailure("unsupported_target", message, { block: entry.id });
      if (entry.node.type !== "table") throw unsupported("Use the table id for cell shading.");
      const table = shadeTable(entry.node, op, invalid, unsupported);
      if (table === entry.node) return unchanged(op.op, model);
      const nodes = model.nodes.slice();
      nodes[entry.bodyIndex] = replaceNestedTable(index, entry, table, unsupported);
      return {
        model: { ...model, nodes },
        result: { op: op.op, changed: [entry.id], created: [], removed: [] },
      };
    }
    case "formatText":
      return formatText(model, op, options);
    case "splitParagraph":
      return splitParagraph(model, op, options);
    case "joinParagraphs":
      return joinParagraphs(model, op, options);
    case "addComment":
      return addComment(model, op);
    case "insertTable":
    case "editTable":
      return tableEdit(model, op, options);
    case "insertAtOffset":
      return insertAtOffset(model, op, options);
    case "insertParagraphs":
      return insertParagraphs(model, op, batch.spacing);
    case "deleteBlock":
      return deleteBlock(model, op, options);
    case "setParagraphStyle":
      return setParagraphStyle(model, op, options, batch.spacing);
  }
}

/**
 * Applies a batch of edits to a document and returns the edited copy. Nothing
 * here knows about React, the DOM or a selection: the same call serves an open
 * editor and a server with no editor at all.
 *
 * Each op sees the result of the ones before it, so an op may name a block an
 * earlier op created. The batch is all-or-nothing unless `onRefusal` is
 * "skip", in which case an op that cannot be applied is left out and listed.
 */
export function applyDocxOps(
  model: DocModel,
  ops: readonly unknown[],
  options: DocxApplyOpsOptions = {}
): DocxApplyOpsResult {
  return applyDocxOpsWithSteps(model, ops, options);
}

export function applyDocxOpsWithSteps(
  model: DocModel,
  ops: readonly unknown[],
  options: DocxApplyOpsOptions,
  onStep?: (op: DocxOp, before: DocModel) => void
): DocxApplyOpsResult {
  if (!Array.isArray(ops)) {
    return {
      ok: false,
      error: { index: 0, code: "invalid_op", message: '"ops" must be a list.' },
    };
  }

  let current = model;
  const needsSpacing = ops.some(op => isRecord(op) &&
    (op.op === "insertParagraphs" || (op.op === "setParagraphStyle" && op.heading !== undefined)));
  const batch = { spacing: needsSpacing ? bodySpacing(model) : undefined };
  const results: DocxOpResult[] = [];
  const touched = new Set<DocxBlockId>();
  const rewritten = new Set<DocxBlockId>();
  const bodyEdits: DocxBodyEdit[] = [];
  const refused: DocxOpError[] = [];
  // A skipped deletion must not leave a second table beside the protected one.
  const replacements = new Map<number, string>();
  let initial: DocxBlockIndex | undefined;
  if (options.onRefusal === "skip" && ops.some(op => isRecord(op) && op.op === "insertTable")) {
    initial = indexDocxBlocks(model);
    for (const op of ops) {
      if (!isRecord(op) || op.op !== "deleteBlock" || typeof op.block !== "string") continue;
      const entry = findDocxBlock(initial, op.block);
      if (entry?.node.type === "table" && withoutAllowed(protectedTableContents(entry.node), options.allowLoss).length) {
        replacements.set(entry.bodyIndex, entry.id);
        replacements.set(entry.bodyIndex + 1, entry.id);
      }
    }
  }
  for (let at = 0; at < ops.length; at += 1) {
    try {
      const op = parseOp(ops[at]);
      if (op.op === "insertTable" && initial && replacements.size) {
        const ref = op.before ?? op.after;
        const anchor = ref ? findDocxBlock(initial, ref) : undefined;
        const position = anchor ? anchor.bodyIndex + (op.after ? 1 : 0) : model.nodes.length;
        const block = (!ref || anchor) && replacements.get(position);
        if (block) {
          throw new OpFailure("protected_content", "Cannot replace a protected table. Edit the text in its existing cells.", { block });
        }
      }
      const step = runOp(current, op, options, batch);
      onStep?.(op, current);
      current = step.model;
      results.push({ index: at, ...step.result });
      for (const id of [
        ...step.result.changed,
        ...step.result.created,
        ...step.result.removed,
      ]) {
        touched.add(id);
      }
      step.rewritten?.forEach((id) => rewritten.add(id));
      if (step.bodyEdit) {
        bodyEdits.push(step.bodyEdit);
      }
    } catch (error) {
      if (!(error instanceof OpFailure)) {
        throw error;
      }
      const failure: DocxOpError = {
        index: at,
        code: error.code,
        message: error.message,
        ...error.detail,
      };
      if (options.onRefusal !== "skip") {
        return { ok: false, error: failure };
      }
      refused.push(failure);
    }
  }
  return {
    ok: true,
    model: current,
    results,
    touched: [...touched],
    rewritten: [...rewritten],
    bodyEdits,
    refused,
  };
}

/**
 * The edits of a batch that were made, each insert with the ids its new blocks
 * were given written into it. Applying the list again to the document the
 * batch started from gives the same document with the same ids, which is how a
 * server that keeps no document between requests rebuilds one: the file, plus
 * every list recorded so far, in order.
 */
export function pinDocxOps(
  ops: readonly unknown[],
  results: readonly DocxOpResult[]
): DocxOp[] {
  return results.map((result) => {
    const op = ops[result.index] as DocxOp;
    return result.created.length > 0
      ? ({ ...op, ids: result.created } as DocxOp)
      : op;
  });
}

/**
 * What stops this paragraph's text from being changed, if anything. Works by
 * trying a harmless edit, so the answer cannot drift from what `applyDocxOps`
 * would do.
 */
export function textEditBlockers(
  model: DocModel,
  index: DocxBlockIndex,
  entry: DocxBlockEntry,
  options: DocxApplyOpsOptions = {}
): DocxProtectedKind[] {
  if (entry.node.type !== "paragraph") {
    return [];
  }
  const text = paragraphText(entry.node);
  try {
    editText(
      model,
      index,
      entry as DocxBlockEntry & { node: ParagraphNode },
      "replaceText",
      `${text} `,
      { start: text.length, end: text.length },
      options
    );
    return [];
  } catch (error) {
    if (error instanceof OpFailure) {
      return error.detail.protected ?? [];
    }
    throw error;
  }
}
