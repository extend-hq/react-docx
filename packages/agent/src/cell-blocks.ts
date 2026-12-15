import {
  sourceTableCells,
  type DocModel,
  type DocNode,
  type TableNode,
} from "@extend-ai/react-docx-doc-model";
import { prepareModelForSerialization } from "@extend-ai/react-docx-serializer";
import { wasmModelToDocumentXmlSync } from "@extend-ai/react-docx-wasm";
import type { DocxApplyOpsOptions } from "./apply";
import { findDocxBlock, indexDocxBlocks, type DocxBlockEntry } from "./blocks";
import { allocateIds, invalid, OpFailure, type Step } from "./op-core";
import { xmlTree } from "./revision-xml";
import type { DocxOp } from "./types";

function unsupported(message: string): never {
  throw new OpFailure("unsupported_target", message);
}

function failMapping(): never {
  unsupported("Cannot safely map this cell to the original table markup.");
}

const finalParagraph = "Keep a final paragraph inside a table cell. To empty it, set its text to an empty string.";

function position(table: TableNode, entry: DocxBlockEntry) {
  const r = entry.parent!.rowIndex;
  const row = table.rows[r] ?? failMapping();
  const c = row.cells.findIndex(cell => cell.nodes.includes(entry.node));
  const cell = row.cells[c] ?? failMapping();
  if (cell.style?.vMergeContinuation)
    unsupported("Edit the first cell of a vertically merged region.");
  return { r, c, row, cell };
}

function cellTarget(op: DocxOp) {
  switch (op.op) {
    case "insertParagraphs":
    case "insertTable":
    case "insertHtml":
    case "insertOoxml":
      return op.before ?? op.after;
    case "insertAtOffset":
      return op.paragraphs ? op.block : undefined;
    case "addComment":
    case "deleteBlock":
    case "splitParagraph":
    case "joinParagraphs":
    case "editTable":
      return op.block;
  }
}

export function runCellOp(
  model: DocModel, op: DocxOp, _options: DocxApplyOpsOptions,
  runBody: (model: DocModel, op: DocxOp) => Step
): Step | undefined {
  const ref = cellTarget(op);
  if (!ref) return;
  const index = indexDocxBlocks(model);
  const entry = findDocxBlock(index, ref);
  if (!entry?.parent) return;
  const parent = index.byId.get(entry.parent.table);
  if (!parent || parent.node.type !== "table") failMapping();
  const { cell } = position(parent.node, entry);
  if (op.op === "deleteBlock" && cell.nodes.length === 1) unsupported(finalParagraph);
  const local = { ...op };
  if ("block" in local) local.block = entry.id;
  else if ("before" in local && local.before) local.before = entry.id;
  else if ("after" in local) local.after = entry.id;
  if (local.op === "joinParagraphs") {
    const other = findDocxBlock(index, local.next);
    if (!other || !cell.nodes.includes(other.node))
      unsupported("Join adjacent paragraphs within the same cell.");
    local.next = other.id;
  }
  const shadow: DocModel = {
    ...model, nodes: cell.nodes,
    metadata: { ...model.metadata, sections: undefined, sectionPropertiesXml: undefined },
  };
  let step = runBody(shadow, local);
  if (step.model.nodes.at(-1)?.type !== "paragraph") unsupported(finalParagraph);
  // An id replayed elsewhere may be ahead of the allocator's current counter.
  if (step.result.created.some(id => findDocxBlock(index, id))) {
    if ("ids" in local && local.ids)
      throw invalid("A new cell block id already exists in the document.");
    const ids = allocateIds(index, step.result.created.length);
    step = runBody(shadow, { ...local, ids } as DocxOp);
  }
  const nodes = model.nodes.slice();
  let current = entry;
  let updated = step.model.nodes;
  while (current.parent) {
    const table = index.byId.get(current.parent.table);
    if (!table || table.node.type !== "table" || table.depth >= current.depth) failMapping();
    if (current !== entry) {
      const outer = position(table.node, current).cell;
      updated = outer.nodes.map(node => node === current.node ? updated[0]! : node);
    }
    updated = [replaceCell(table.node, current, updated, step.model)];
    current = table;
  }
  nodes[entry.bodyIndex] = updated[0]!;
  const metadata = step.model.metadata === shadow.metadata ? model.metadata : {
    ...step.model.metadata, sections: model.metadata.sections,
    sectionPropertiesXml: model.metadata.sectionPropertiesXml,
  };
  return { model: { ...model, nodes, metadata }, result: step.result, rewritten: step.rewritten };
}

/** A newly inserted table must expose source markup on its descendants for subsequent edits. */
export function bindSource(node: DocNode, sourceXml: string): DocNode {
  if (node.type === "paragraph") return { ...node, sourceXml, sourceTextPatch: undefined };
  const tree = xmlTree(sourceXml);
  const rows = tree.children(tree.root).filter(el => el.tagName === "w:tr");
  if (rows.length !== node.rows.length) failMapping();
  return {
    ...node, sourceXml, sourceTextPatches: undefined,
    rows: node.rows.map((row, r) => {
      const cells = tree.children(rows[r]!).filter(el => el.tagName === "w:tc");
      if (cells.length !== row.cells.length) failMapping();
      return { ...row, cells: row.cells.map((cell, c) => {
        const blocks = tree.children(cells[c]!).filter(el => el.tagName === "w:p" || el.tagName === "w:tbl");
        if (blocks.length !== cell.nodes.length) failMapping();
        return { ...cell, nodes: cell.nodes.map((child, i) => bindSource(child, tree.raw(blocks[i]!))) };
      }) };
    }),
  };
}

function materialize(model: DocModel, nodes: DocNode[]): DocNode[] {
  if (nodes.every(node => node.sourceXml && (node.type === "table" || !node.sourceTextPatch))) return nodes;
  const metadata = {
    ...model.metadata, headerSections: [], footerSections: [], footnotes: [], endnotes: [], comments: [],
  };
  try {
    const prepared = prepareModelForSerialization({ ...model, metadata, nodes });
    const tree = xmlTree(wasmModelToDocumentXmlSync(prepared));
    const body = tree.children(tree.root).find(el => el.tagName === "w:body") ?? failMapping();
    const blocks = tree.children(body).filter(el => el.tagName === "w:p" || el.tagName === "w:tbl");
    if (blocks.length !== nodes.length) failMapping();
    return nodes.map((node, i) => {
      const xml = tree.raw(blocks[i]!);
      if (/\br:(?:id|embed|link)\s*=/.test(xml) && !node.sourceXml)
        unsupported("Cannot safely rebuild external references in this cell.");
      return bindSource(node, xml);
    });
  } catch (error) {
    if (error instanceof OpFailure) throw error;
    failMapping();
  }
}

function deferredMarkup(node: DocNode): string[] {
  if (node.type === "table") return (node.sourceTextPatches ?? []).map(patch => patch.sourceParagraphXml);
  return node.sourceTextPatch && node.sourceXml ? [node.sourceXml] : [];
}

/** Change just the direct child span, retaining row properties, other cells and unchanged blocks. */
function replaceCell(table: TableNode, entry: DocxBlockEntry, next: DocNode[], model: DocModel): TableNode {
  const { r, c, row, cell } = position(table, entry);
  const original = cell.nodes;
  let { sourceXml, sourceTextPatches } = table;
  if (sourceXml) {
    const { tc, children } = sourceTableCells(table)?.[r]?.[c] ?? failMapping();
    if (children.some(el => /^w:cell(?:Del|Ins|Merge)$/.test(el.tagName)))
      unsupported("Resolve this cell's pending revision before changing its structure.");
    const tree = xmlTree(sourceXml.slice(tc.start, tc.end));
    const blocks = tree.children(tree.root).filter(el => el.tagName !== "w:tcPr");
    if (blocks.length !== original.length || blocks.some((el, i) => {
      const node = original[i]!;
      return el.tagName !== (node.type === "table" ? "w:tbl" : "w:p") ||
        (node.sourceXml && tree.raw(el) !== node.sourceXml);
    })) failMapping();

    let first = 0, end = original.length, newEnd = next.length;
    while (first < end && original[first] === next[first]) first++;
    while (first < end && first < newEnd && original[end - 1] === next[newEnd - 1]) {
      end--;
      newEnd--;
    }
    const start = tc.start + (blocks[first]?.start ?? tree.root.closeStart);
    const stop = end > first ? tc.start + blocks[end - 1]!.end : start;
    const changed = materialize(model, next.slice(first, newEnd));
    next = [...original.slice(0, first), ...changed, ...original.slice(end)];
    sourceXml = sourceXml.slice(0, start) + changed.map(node => node.sourceXml).join("") + sourceXml.slice(stop);
    if (sourceTextPatches?.length) {
      const xml = sourceXml;
      const retained = new Set(changed.flatMap(deferredMarkup));
      const replaced = new Set(original.slice(first, end).flatMap(deferredMarkup));
      sourceTextPatches = sourceTextPatches.filter(({ sourceParagraphXml: source }) => {
        if (replaced.has(source) && !retained.has(source)) return false;
        const at = xml.indexOf(source);
        if (at < 0 || at !== xml.lastIndexOf(source)) failMapping();
        return true;
      });
      if (!sourceTextPatches.length) sourceTextPatches = undefined;
    }
  }
  const rows = table.rows.slice();
  const cells = row.cells.slice();
  cells[c] = { ...cell, nodes: next };
  rows[r] = { ...row, cells };
  return { ...table, rows, sourceXml, sourceTextPatches };
}
