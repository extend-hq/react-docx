import type {
  DocModel,
  DocNode,
  DocumentSection,
  ParagraphNode,
  TableNode,
} from "@extend-ai/react-docx-doc-model";
import {
  findDocxBlock,
  indexDocxBlocks,
  type DocxBlockEntry,
  type DocxBlockIndex,
} from "./blocks";
import { paragraphText } from "./text";
import type { DocxBlockId } from "./types";

export interface DocxBlockDiff {
  /** Blocks in both documents whose text or style differs. */
  changed: DocxBlockId[];
  /** Blocks only the second document has. */
  created: DocxBlockId[];
  /** Blocks only the first document has. */
  removed: DocxBlockId[];
}

function sameJson(left: unknown, right: unknown): boolean {
  return left === right || JSON.stringify(left) === JSON.stringify(right);
}

function sameParagraph(before: ParagraphNode, after: ParagraphNode): boolean {
  if (before === after) {
    return true;
  }
  if (
    before.sourceXml !== after.sourceXml ||
    paragraphText(before) !== paragraphText(after)
  ) {
    return false;
  }
  // A paragraph that still has its original markup is saved from that markup,
  // so equal markup and equal text mean an equal paragraph. Most commands in
  // the editor copy the whole model, and this is what keeps a comparison after
  // one of them from having to look inside every paragraph.
  return (
    before.sourceXml !== undefined ||
    (sameJson(before.children, after.children) &&
      sameJson(before.style, after.style))
  );
}

/** A table's own shape and settings, leaving out what its cells hold. */
function tableFrame(table: TableNode): unknown {
  return {
    style: table.style,
    rows: table.rows.map((row) => ({
      style: row.style,
      cells: row.cells.map((cell) => ({
        style: cell.style,
        blocks: cell.nodes.map((node) => node.blockId),
      })),
    })),
  };
}

function sameBlock(
  before: ParagraphNode | TableNode,
  after: ParagraphNode | TableNode
): boolean {
  if (before === after) {
    return true;
  }
  if (before.type === "paragraph") {
    return after.type === "paragraph" && sameParagraph(before, after);
  }
  return (
    after.type === "table" && sameJson(tableFrame(before), tableFrame(after))
  );
}

/**
 * Which blocks differ between two versions of a document. A change inside a
 * table is reported on the paragraph that changed, not on the table as well.
 */
export function diffDocxBlocks(before: DocModel, after: DocModel): DocxBlockDiff {
  const diff: DocxBlockDiff = { changed: [], created: [], removed: [] };
  if (before === after) {
    return diff;
  }
  const from = indexDocxBlocks(before);
  const to = indexDocxBlocks(after);
  for (const entry of from.entries) {
    if (entry.id && !to.byId.has(entry.id)) {
      diff.removed.push(entry.id);
    }
  }
  for (const entry of to.entries) {
    if (!entry.id) {
      continue;
    }
    const earlier = from.byId.get(entry.id);
    if (!earlier) {
      diff.created.push(entry.id);
    } else if (!sameBlock(earlier.node, entry.node)) {
      diff.changed.push(entry.id);
    }
  }
  return diff;
}

function shiftSections(
  sections: DocumentSection[] | undefined,
  position: number,
  delta: number
): DocumentSection[] | undefined {
  if (!sections?.some((section) => section.startNodeIndex > position)) {
    return sections;
  }
  return sections.map((section) =>
    section.startNodeIndex > position
      ? { ...section, startNodeIndex: section.startNodeIndex + delta }
      : section
  );
}

/** Where a body-level block sits in `model.nodes`, or -1. */
function bodyPosition(index: DocxBlockIndex, id: DocxBlockId | undefined): number {
  const entry = id ? index.byId.get(id) : undefined;
  return entry && entry.depth === 0 ? entry.bodyIndex : -1;
}

function occurrences(text: string, part: string): number {
  let count = 0;
  for (
    let at = text.indexOf(part);
    part.length > 0 && at >= 0;
    at = text.indexOf(part, at + part.length)
  ) {
    count += 1;
  }
  return count;
}

/**
 * Puts one paragraph of a table cell back and leaves the rest of the table as
 * it is. Returns nothing where that cannot be done exactly, in which case the
 * whole table has to go back instead.
 */
function revertCellParagraph(
  table: TableNode,
  earlier: TableNode,
  now: DocxBlockEntry,
  then: DocxBlockEntry
): TableNode | undefined {
  if (
    now.depth !== 1 ||
    then.depth !== 1 ||
    now.node.type !== "paragraph" ||
    then.node.type !== "paragraph" ||
    !now.parent
  ) {
    return undefined;
  }
  const paragraph = then.node;
  if (now.node === paragraph) {
    return table;
  }
  // A table that is still saved from its original markup has each of its
  // paragraphs in that markup. One whose text was changed is there in one of
  // two ways: as it was, with a record of the edit filed under its markup, or
  // as it is now, when its text was changed inside its markup. Either way the
  // paragraph is found by its markup, and can only be put back when that
  // names one place in the table and the earlier paragraph has markup to put
  // there.
  let sourceXml = table.sourceXml;
  const held = now.node.sourceXml;
  const put = paragraph.sourceXml;
  if (sourceXml !== undefined) {
    if (
      held === undefined ||
      put === undefined ||
      occurrences(sourceXml, held) !== 1
    ) {
      return undefined;
    }
    if (held !== put) {
      if (occurrences(sourceXml, put) !== 0) {
        return undefined;
      }
      const at = sourceXml.indexOf(held);
      sourceXml =
        sourceXml.slice(0, at) + put + sourceXml.slice(at + held.length);
    }
  }
  const { rowIndex, cellIndex } = now.parent;
  const row = table.rows[rowIndex];
  const cell = row?.cells[cellIndex];
  const at = cell ? cell.nodes.indexOf(now.node) : -1;
  if (!row || !cell || at < 0) {
    return undefined;
  }

  const nodes = [...cell.nodes];
  nodes[at] = paragraph;
  const cells = [...row.cells];
  cells[cellIndex] = { ...cell, nodes };
  const rows = [...table.rows];
  rows[rowIndex] = { ...row, cells };
  const { sourceTextPatches, ...rest } = table;
  if (sourceXml === undefined) {
    return { ...rest, rows };
  }
  // The record of an edit to this paragraph goes, whichever markup it was
  // filed under, and the one the earlier table held for it comes back.
  const kept = (sourceTextPatches ?? []).filter(
    (patch) =>
      patch.sourceParagraphXml !== held && patch.sourceParagraphXml !== put
  );
  const original = earlier.sourceTextPatches?.find(
    (patch) => patch.sourceParagraphXml === put
  );
  const patches = original ? [...kept, original] : kept;
  return patches.length > 0
    ? { ...rest, sourceXml, rows, sourceTextPatches: patches }
    : { ...rest, sourceXml, rows };
}

/**
 * Puts the named blocks back to how they were in an earlier version of the
 * document and leaves everything else as it is now. This is what "discard" is
 * for one change out of several, and it still works after other edits have
 * been made since.
 *
 * A changed block is replaced by its earlier self, original markup included.
 * A block that has been added since is removed, and one that has been removed
 * is put back after the nearest block before it that is still there. A
 * paragraph in a table cell is put back on its own. One in a table that sits
 * inside another table is put back along with the rest of the outer table.
 */
export function revertDocxBlocks(
  current: DocModel,
  base: DocModel,
  ids: readonly DocxBlockId[]
): DocModel {
  if (current === base || ids.length === 0) {
    return current;
  }
  const baseIndex = indexDocxBlocks(base);
  let nodes: DocNode[] = current.nodes;
  let sections = current.metadata.sections;

  if (ids.length > 1 && ids.every(id => !findDocxBlock(baseIndex, id))) {
    const index = indexDocxBlocks(current);
    const entries = ids.map(id => findDocxBlock(index, id));
    if (entries.every(entry => !entry || entry.depth === 0)) {
      const removed = new Set(entries.flatMap(entry => entry ? [entry.bodyIndex] : []));
      if (!removed.size) return current;
      nodes = nodes.filter((_, at) => !removed.has(at));
      if (!sections?.length) return { ...current, nodes };
      const removedBefore = new Uint32Array(current.nodes.length + 1);
      for (let at = 0; at < current.nodes.length; at++) {
        removedBefore[at + 1] = removedBefore[at]! + Number(removed.has(at));
      }
      sections = sections.map(section => {
        const shift = removedBefore[Math.min(current.nodes.length, section.startNodeIndex)] ?? 0;
        return shift ? { ...section, startNodeIndex: section.startNodeIndex - shift } : section;
      });
      return { ...current, nodes, metadata: { ...current.metadata, sections } };
    }
  }

  for (const id of ids) {
    const nowIndex = indexDocxBlocks({ ...current, nodes });
    const now = findDocxBlock(nowIndex, id);
    const then = findDocxBlock(baseIndex, id);
    // The unit that is put back, taken out or put in is always a block of the
    // body: the block itself, or the table that holds it.
    const unit = then
      ? base.nodes[then.bodyIndex]
      : now
        ? nodes[now.bodyIndex]
        : undefined;
    const before = bodyPosition(baseIndex, unit?.blockId);
    const after = bodyPosition(nowIndex, unit?.blockId);

    if (before >= 0 && after >= 0) {
      const present = nodes[after]!;
      const earlier = base.nodes[before]!;
      const replacement =
        (now && then && present.type === "table" && earlier.type === "table"
          ? revertCellParagraph(present, earlier, now, then)
          : undefined) ?? earlier;
      if (present !== replacement) {
        nodes = [...nodes];
        nodes[after] = replacement;
      }
    } else if (after >= 0 && now?.depth === 0) {
      nodes = nodes.filter((_, at) => at !== after);
      sections = shiftSections(sections, after, -1);
    } else if (before >= 0 && after < 0) {
      // After the nearest earlier neighbour that is still there, else first.
      let position = 0;
      for (let at = before - 1; at >= 0; at -= 1) {
        const found = bodyPosition(nowIndex, base.nodes[at]!.blockId);
        if (found >= 0) {
          position = found + 1;
          break;
        }
      }
      nodes = [
        ...nodes.slice(0, position),
        base.nodes[before]!,
        ...nodes.slice(position),
      ];
      sections = shiftSections(sections, position, 1);
    }
  }

  if (nodes === current.nodes) {
    return current;
  }
  return sections === current.metadata.sections
    ? { ...current, nodes }
    : { ...current, nodes, metadata: { ...current.metadata, sections } };
}
