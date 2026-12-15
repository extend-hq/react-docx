import { allocateBlockId, type DocModel, type DocNode, type DocumentSection, type ParagraphNode } from "@extend-ai/react-docx-doc-model";
import { prepareModelForSerialization } from "@extend-ai/react-docx-serializer";
import { wasmModelToDocumentXmlSync } from "@extend-ai/react-docx-wasm";
import type { DocxApplyOpsOptions, DocxBodyEdit } from "./apply";
export type { DocxApplyOpsOptions } from "./apply";
import {
  findDocxBlock, indexDocxBlocks, isStaleDocxBlockId, shortDocxBlockId,
  type DocxBlockEntry, type DocxBlockIndex,
} from "./blocks";
import { describeProtectedKinds, withoutAllowed } from "./protect";
import { locateQuote, paragraphText } from "./text";
import { xmlTree } from "./revision-xml";
import type { JsonSchema } from "./tool";
import type { DocxBlockId, DocxOp, DocxProtectedKind, DocxOpError, DocxOpErrorCode, DocxOpResult } from "./types";

export interface OpDefinition {
  fields: string[];
  help: string;
  properties?: Record<string, JsonSchema>;
  label: string;
  tracking?: "native" | "direct";
}

export class OpFailure extends Error {
  constructor(
    readonly code: DocxOpErrorCode,
    message: string,
    readonly detail: Pick<DocxOpError, "block" | "protected" | "insertions" | "replacement"> = {}
  ) {
    super(message);
  }
}

export interface Step {
  model: DocModel;
  result: Omit<DocxOpResult, "index">;
  rewritten?: DocxBlockId[];
  bodyEdit?: DocxBodyEdit;
  bodyEdits?: DocxBodyEdit[];
}

export function invalid(message: string): OpFailure {
  return new OpFailure("invalid_op", message);
}

/** Serialize the current runs so pending text and formatting patches survive structural edits. */
export function materializeParagraph(model: DocModel, paragraph: ParagraphNode): string {
  const metadata = {
    ...model.metadata, sections: undefined, sectionPropertiesXml: undefined,
    headerSections: [], footerSections: [], footnotes: [], endnotes: [], comments: [],
  };
  try {
    const xml = wasmModelToDocumentXmlSync(prepareModelForSerialization({
      ...model, metadata, nodes: [paragraph],
    }));
    const tree = xmlTree(xml);
    const body = tree.children(tree.root).find(el => el.tagName === "w:body");
    const p = body && tree.children(body).find(el => el.tagName === "w:p");
    if (p) return tree.raw(p);
  } catch {
    // A partial rewrite could discard unrelated runs.
  }
  throw new OpFailure("unsupported_target", "Cannot safely rewrite this paragraph.", { block: paragraph.blockId });
}

const CONTROL_CHARACTERS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/;
const MESSAGE_TEXT_LIMIT = 240;

export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function quoted(text: string): string {
  return JSON.stringify(
    text.length > MESSAGE_TEXT_LIMIT
      ? `${text.slice(0, MESSAGE_TEXT_LIMIT)}…`
      : text
  );
}

export function blockId(
  source: Record<string, unknown>,
  key: string,
  required: true
): string;
export function blockId(
  source: Record<string, unknown>,
  key: string,
  required: false
): string | undefined;
export function blockId(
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

export function documentText(source: Record<string, unknown>, key: string): string {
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

export function parseQuote(value: Record<string, unknown>) {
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

export function requireBlock(index: DocxBlockIndex, ref: DocxBlockId): DocxBlockEntry {
  const entry = findDocxBlock(index, ref);
  if (!entry) {
    throw new OpFailure(
      "block_not_found",
      isStaleDocxBlockId(index, ref)
        ? `No block has the id ${JSON.stringify(ref)}. It was given out for an earlier copy of this document, and ids do not carry over from one copy to the next. Read the document again and use the ids from that read.`
        : `No block has the id ${JSON.stringify(ref)}. Ids come from the read and find tools. Read the intended story again if the block has moved or been deleted.`,
      { block: ref }
    );
  }
  return entry;
}

export function requireParagraph(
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

export function refuseLoss(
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

export function unchanged(op: DocxOp["op"], model: DocModel): Step {
  return { model, result: { op, changed: [], created: [], removed: [] } };
}

export function quoteTarget(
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

/**
 * Sections are recorded by the index of their first block. A section that
 * starts exactly where blocks are added keeps its start, so the new blocks
 * join it: that is where they land in the saved file too, after the previous
 * section's closing paragraph.
 */
export function shiftSections(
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

export function withBody(
  model: DocModel,
  nodes: DocNode[],
  sections: DocumentSection[] | undefined
): DocModel {
  return sections === model.metadata.sections
    ? { ...model, nodes }
    : { ...model, nodes, metadata: { ...model.metadata, sections } };
}

export function requireBodyBlock(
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

export function allocateIds(index: DocxBlockIndex, count: number, ids?: string[]): string[] {
  if (ids && ids.length !== count) throw invalid("Expected one id per new block.");
  const used = new Set<DocxBlockId>();
  return Array.from({ length: count }, (_, at) => {
    let id = ids?.[at];
    if (id === undefined) {
      do { id = allocateBlockId(); } while (index.byId.has(id) || used.has(id));
    } else if (!id || findDocxBlock(index, id) || used.has(id)) {
      throw invalid(`The id ${JSON.stringify(id)} is empty or already names a block.`);
    }
    used.add(id);
    return id;
  });
}
