import {
  normalizeDocModel,
  revisionLinks,
  withRevisionLinks,
  retainSourceDrawingXml,
  type DocModel,
  type DocNode,
  type TableNode,
} from "@extend-ai/react-docx-doc-model";
import {
  createMinimalDocxPackage,
  type OoxmlPackage,
} from "@extend-ai/react-docx-ooxml-core";
import {
  mapsToWasmPackage,
  wasmBuildDocModelFromPackageSync,
  wasmModelToDocumentXmlSync,
} from "@extend-ai/react-docx-wasm";
import { deletedTableCells } from "./blocks";
import { currentParagraphXml } from "@extend-ai/react-docx-editor-ops";
import { prepareModelForSerialization } from "@extend-ai/react-docx-serializer";
import { applyDocxOpsWithSteps } from "./apply";
import { revertDocxBlocks } from "./diff";
import {
  xmlTree,
  markBlock,
  markParagraphBreak,
  revisedParagraph,
  reviseTable,
  revisionWriter,
  type RevisionAuthor,
} from "./revision-xml";
import { describeEdit, matchesReview, type DocxProposal } from "./proposal";
import type { DocxBlockId, DocxLossPolicy, DocxOp } from "./types";

export type { RevisionAuthor as DocxRevisionAuthor };

function bodyOf(xml: string, model: DocModel) {
  const tree = xmlTree(xml);
  const body = tree.children(tree.root).find((e) => e.tagName === "w:body");
  if (!body) throw new Error("Cannot locate the Word document body.");
  const blocks: typeof tree.elements = [];
  function collect(parent: typeof tree.root) {
    for (const child of tree.children(parent)) {
      if (child.tagName === "w:p" || child.tagName === "w:tbl")
        blocks.push(child);
      else if (["w:sdt", "w:sdtContent", "w:customXml"].includes(child.tagName))
        collect(child);
    }
  }
  collect(body);
  if (
    blocks.length !== model.nodes.length ||
    blocks.some(
      (e, i) => (e.tagName === "w:p") !== (model.nodes[i]!.type === "paragraph")
    )
  ) {
    throw new Error(
      "This document contains wrapped body blocks that cannot be mapped to Word revisions safely."
    );
  }
  return { tree, body, blocks };
}

function restoreIds(parsed: DocNode, source: DocNode): DocNode {
  parsed.blockId = source.blockId;
  if (parsed.type === "table" && source.type === "table") {
    const deleted = deletedTableCells(parsed);
    const hidden = deletedTableCells(source);
    parsed.rows.forEach((row, r) => {
      let column = 0;
      row.cells.forEach((cell, c) => {
        if (deleted?.[r]?.has(c)) {
          cell.nodes.forEach((node, i) => {
            node.blockId = parsed.blockId + "/deleted/" + r + "/" + c + "/" + i;
          });
          return;
        }
        while (hidden?.[r]?.has(column)) column++;
        const nodes = source.rows[r]?.cells[column++]?.nodes;
        cell.nodes.forEach((child, i) => {
          if (nodes?.[i]) restoreIds(child, nodes[i]!);
        });
      });
    });
  }
  return parsed;
}

function updatedSource(node: DocNode) {
  if (node.type === "paragraph") {
    if (node.children.some(child => child.type !== "text")) return;
    return currentParagraphXml(node);
  }
  let xml = node.sourceXml;
  if (!xml || !node.sourceTextPatches?.length) return;
  for (const { paragraph, sourceParagraphXml } of node.sourceTextPatches) {
    const start = xml.indexOf(sourceParagraphXml);
    if (!sourceParagraphXml || start < 0 || start !== xml.lastIndexOf(sourceParagraphXml)) return;
    const replacement = currentParagraphXml(paragraph);
    if (!replacement) return;
    xml = xml.slice(0, start) + replacement + xml.slice(start + sourceParagraphXml.length);
  }
  return xml;
}

/** Reuse the original markup only when the whole body still matches it verbatim. */
function retainedBodyEdits(before: DocModel, after: DocModel, source?: string) {
  if (!source || !before.nodes.length || before.nodes.length !== after.nodes.length) return;
  const previous: string[] = [];
  const current: string[] = [];
  for (const [i, node] of before.nodes.entries()) {
    const updated = after.nodes[i]!;
    if (!node.sourceXml || (node.type === "table" ? node.sourceTextPatches?.length : node.sourceTextPatch))
      return;
    previous.push(node.sourceXml);
    if (node === updated) {
      current.push(node.sourceXml);
      continue;
    }
    if (node.type !== updated.type || node.blockId !== updated.blockId) return;
    const xml = updatedSource(updated);
    if (!xml || xml === node.sourceXml) return;
    current.push(xml);
  }
  const body = previous.join("");
  const start = source.indexOf(body);
  if (start < 0) return;
  return { oldXml: source, newXml: source.slice(0, start) + current.join("") + source.slice(start + body.length) };
}

/** Produces a model with Word revision markup without changing either input. */
function recordDocxRevisions(
  before: DocModel,
  after: DocModel,
  author: RevisionAuthor = {},
  base?: OoxmlPackage
): DocModel {
  if (before === after) return before;
  const links = [...new Set([...revisionLinks(before), ...revisionLinks(after)])];
  base = withRevisionLinks(base, after.metadata.sourcePartNames?.document, links);
  const pkg = mapsToWasmPackage(base ?? createMinimalDocxPackage());
  const serialize = (model: DocModel) =>
    wasmModelToDocumentXmlSync(prepareModelForSerialization(retainSourceDrawingXml(model, base)), pkg);
  const partName =
    after.metadata.sourcePartNames?.document ?? "word/document.xml";
  const retained = retainedBodyEdits(before, after, base?.parts.get(partName)?.content);
  const oldXml = retained?.oldXml ?? serialize(before);
  const newXml = retained?.newXml ?? serialize(after);
  const old = bodyOf(oldXml, before),
    next = bodyOf(newXml, after);
  const writer = revisionWriter(
    [
      oldXml,
      ...Object.values(pkg.parts)
        .filter((part) => part.name !== partName)
        .map((part) => part.content),
    ],
    author
  );
  const oldIndex = new Map(before.nodes.map((node, i) => [node.blockId, i]));
  const newIndex = new Map(after.nodes.map((node, i) => [node.blockId, i]));
  const order: {
    node: DocNode;
    xml: string;
    mark?: "ins" | "del";
    changed: boolean;
    leading: string;
  }[] = [];
  let lastOld = 0;
  function removed(i: number) {
    const node = before.nodes[i]!;
    order.push({
      node,
      xml: markBlock(old.tree.raw(old.blocks[i]!), "del", writer),
      mark: "del",
      changed: true,
      leading: "",
    });
  }
  let cursor = next.body.openEnd;
  for (const [i, node] of after.nodes.entries()) {
    const el = next.blocks[i]!;
    const leading = newXml.slice(cursor, el.start);
    cursor = el.end;
    const at = oldIndex.get(node.blockId);
    if (at === undefined) {
      order.push({
        node,
        xml: markBlock(next.tree.raw(el), "ins", writer),
        mark: "ins",
        changed: true,
        leading,
      });
      continue;
    }
    while (lastOld < at) {
      if (!newIndex.has(before.nodes[lastOld]!.blockId)) removed(lastOld);
      lastOld++;
    }
    lastOld = at + 1;
    const previous = old.tree.raw(old.blocks[at]!);
    const current = next.tree.raw(el);
    const changed = previous !== current;
    const xml = !changed
      ? current
      : node.type === "paragraph"
      ? revisedParagraph(previous, current, writer)
      : reviseTable(previous, current, writer, before.nodes[at] as TableNode, node);
    order.push({ node, xml, changed, leading });
  }
  for (; lastOld < before.nodes.length; lastOld++)
    if (!newIndex.has(before.nodes[lastOld]!.blockId)) removed(lastOld);
  for (let start = 0; start < order.length; ) {
    const { mark, node } = order[start]!;
    if (!mark || node.type !== "paragraph") {
      start++;
      continue;
    }
    let end = start + 1;
    while (
      end < order.length &&
      order[end]!.mark === mark &&
      order[end]!.node.type === "paragraph"
    )
      end++;
    // A break can merge two paragraphs only when there is a paragraph on its other side.
    const endsBeforeTableOrEnd = order[end]?.node.type !== "paragraph";
    const offset =
      endsBeforeTableOrEnd &&
      start > 0 &&
      order[start - 1]!.node.type === "paragraph" &&
      !order[start - 1]!.mark
        ? -1
        : 0;
    for (let i = start; i < end; i++) {
      const target = order[i + offset]!;
      target.xml = markParagraphBreak(target.xml, mark, writer);
      target.changed = true;
    }
    start = end;
  }
  const xml =
    newXml.slice(0, next.body.openEnd) +
    order.map((item) => item.leading + item.xml).join("") +
    newXml.slice(cursor);
  pkg.parts[partName] = { name: partName, content: xml };
  const parsed = normalizeDocModel(
    wasmBuildDocModelFromPackageSync(pkg) as DocModel
  );
  if (parsed.nodes.length !== order.length)
    throw new Error(
      "The tracked document could not preserve its block structure."
    );
  const nodes = order.map((item, i) =>
    item.changed ? restoreIds(parsed.nodes[i]!, item.node) : item.node
  );
  const positions = new Map(
    order.map((item, index) => [item.node.blockId, index])
  );
  const metadata = {
    ...after.metadata,
    ...(links.length ? {revisionLinks:links} : {}),
    sections: after.metadata.sections?.map((section) => ({
      ...section,
      startNodeIndex:
        positions.get(after.nodes[section.startNodeIndex]?.blockId) ??
        section.startNodeIndex,
    })),
  };
  return { ...after, nodes, metadata };
}

function paragraphFormatting(op: DocxOp) {
  return op.op === "formatText" || op.op === "setParagraphStyle";
}

/** Reapply only properties to the marked text so earlier revisions keep their identities. */
function recordFormatting(
  marked: DocModel,
  ops: readonly DocxOp[],
  author: RevisionAuthor,
  pkg?: OoxmlPackage
) {
  const result = applyDocxOpsWithSteps(marked, ops, {});
  if (!result.ok) throw new Error(result.error.message);
  return recordDocxRevisions(marked, result.model, author, pkg);
}

export interface DocxAgentRevisions {
  subscribe(listener: () => void): () => void;
  version(): number;
  readonly pending: boolean;
  stage(
    proposal: DocxProposal,
    author?: RevisionAuthor,
    policy?: DocxLossPolicy
  ): void;
  clear(): void;
  project(model: DocModel): DocModel;
  workingCopy(model: DocModel, author: RevisionAuthor): DocModel;
  revert?(model: DocModel, base: DocModel, blocks: readonly DocxBlockId[]): DocModel | undefined;
  record(before: DocModel, after: DocModel, author: RevisionAuthor, ops?: readonly DocxOp[]): DocModel;
}

export function createDocxAgentRevisions(
  getPackage?: () => OoxmlPackage | undefined
): DocxAgentRevisions {
  const proposals = new Map<
    DocxProposal,
    {
      author: RevisionAuthor;
      explicitDate?: string;
      policy: DocxLossPolicy;
      stop(): void;
    }
  >();
  const history = new WeakMap<
    DocModel,
    { base: DocModel; clean: DocModel; author: RevisionAuthor }
  >();
  function earlier(model: DocModel, author: RevisionAuthor) {
    const entry = history.get(model);
    return entry &&
      entry.author.author === author.author &&
      (!author.date || entry.author.date === author.date)
      ? entry
      : undefined;
  }
  const listeners = new Set<() => void>();
  let version = 0;
  let cache: { model: DocModel; projected: DocModel } | undefined;
  function notify() {
    cache = undefined;
    version++;
    for (const listener of [...listeners]) listener();
  }
  return {
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    version: () => version,
    get pending() {
      return proposals.size > 0;
    },
    stage(proposal, author, policy = {}) {
      if (proposals.has(proposal) || proposal.status !== "open") return;
      let edits = proposal.getSnapshot().edits;
      const stop = proposal.subscribe(() => {
        const snapshot = proposal.getSnapshot();
        if (proposal.status === "open" && snapshot.edits === edits) return;
        edits = snapshot.edits;
        if (proposal.status !== "open") {
          stop();
          proposals.delete(proposal);
        }
        notify();
      });
      proposals.set(proposal, {
        author: { date: new Date().toISOString(), ...author },
        explicitDate: author?.date,
        policy,
        stop,
      });
      notify();
    },
    clear() {
      for (const proposal of [...proposals.keys()]) proposal.discard();
    },
    workingCopy(model, author) {
      return earlier(model, author)?.clean ?? model;
    },
    revert(model, base, blocks) {
      const entry = history.get(model);
      if (!entry || !blocks.length) return undefined;
      const previous = history.get(base);
      const target = base === entry.base ? base : previous?.base === entry.base ? previous.clean : undefined;
      if (!target) return undefined;
      // A paragraph break may live on a neighbouring block. Revert the clean
      // content first so the remaining breaks and their revision IDs agree.
      const clean = revertDocxBlocks(entry.clean, target, blocks);
      if (clean === entry.clean) return model;
      if (clean.nodes.length === target.nodes.length && clean.nodes.every((node, i) => node === target.nodes[i])) {
        return base;
      }
      const marked = recordDocxRevisions(entry.base, clean, entry.author, getPackage?.());
      history.set(marked, { ...entry, clean });
      return marked;
    },
    record(before, after, author, ops) {
      const entry = earlier(before, author);
      const base = entry?.base ?? before;
      const stamp = entry?.author ?? {
        date: new Date().toISOString(),
        ...author,
      };
      // Recompute cell revisions from the original properties when a fill changes again.
      const marked = entry && ops?.length && ops.every(paragraphFormatting)
        ? recordFormatting(before, ops, author, getPackage?.())
        : recordDocxRevisions(base, after, stamp, getPackage?.());
      history.set(marked, { base, clean: after, author: stamp });
      return marked;
    },
    project(model) {
      if (!proposals.size) return model;
      if (cache?.model === model) return cache.projected;
      let base = model;
      let clean = model;
      let author: RevisionAuthor | undefined;
      let beforeFormatting: DocModel | undefined;
      let tail: DocxOp[] = [];
      for (const [proposal, entry] of proposals) {
        if (
          author &&
          (author.author !== entry.author.author ||
            (entry.explicitDate && author.date !== entry.explicitDate))
        ) {
          base = recordDocxRevisions(base, clean, author, getPackage?.());
          clean = base;
          author = undefined;
          beforeFormatting = undefined;
          tail = [];
        }
        author ??= entry.author;
        const reviewed = proposal.getSnapshot().edits;
        let index = 0;
        let conflict = false;
        const outcome = applyDocxOpsWithSteps(
          clean,
          proposal.ops,
          entry.policy,
          (op, before) => {
            if (!matchesReview(describeEdit(op, before), reviewed[index++]!))
              conflict = true;
            if (paragraphFormatting(op)) {
              beforeFormatting ??= before;
              tail.push(op);
            } else {
              beforeFormatting = undefined;
              tail = [];
            }
          }
        );
        if (!outcome.ok)
          throw new Error(
            "Cannot include pending edits: " + outcome.error.message
          );
        if (conflict)
          throw new Error(
            "Pending edits overlap changes to the document. Review or discard the conflicting proposal before downloading."
          );
        clean = outcome.model;
      }
      const pkg = getPackage?.();
      const projected = author && beforeFormatting && beforeFormatting !== base
        ? recordFormatting(recordDocxRevisions(base, beforeFormatting, author, pkg), tail, author, pkg)
        : recordDocxRevisions(base, clean, author, pkg);
      cache = { model, projected };
      return projected;
    },
  };
}
