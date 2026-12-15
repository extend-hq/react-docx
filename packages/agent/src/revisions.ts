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
import { deletedTableCells, indexDocxBlocks, sideStories, storyBlockId, type DocxStorySource } from "./blocks";
import { restoreAuthoredDrawings } from "./drawing-preview";
import { updateStory } from "./stories";
import { packageForStory, partForStory, storyModel } from "./review-stories";
import { requiresAcceptance } from "./tracking-policy";
import { currentParagraphXml } from "@extend-ai/react-docx-editor-ops";
import { prepareModelForSerialization } from "@extend-ai/react-docx-serializer";
import { applyDocxOpsWithSteps } from "./apply";
import { revertDocxBlocks, sameValue } from "./diff";
import {
  xmlTree,
  markBlock,
  markBlockBreaks,
  revisedParagraph,
  reviseTable,
  revisionWriter,
  type RevisionAuthor,
  type Writer,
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

function restoreIds(parsed: DocNode, source: DocNode, writer: Writer): DocNode {
  parsed.blockId = source.blockId;
  if (parsed.type === "paragraph" && source.type === "paragraph") {
    // A new picture has no package relationship until export. Retaining the
    // temporary relationship here would leave the picture without its bytes.
    if (source.children.some(child => child.type === "image" && child.src && !child.sourceXml)) {
      throw new Error("Cannot record a revision around an unsaved picture.");
    }
    restoreAuthoredDrawings(parsed, source);
  }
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
        const current = source.rows[r]?.cells[column++];
        const nodes = current && (writer.cellBlocks.get(current) ?? current.nodes);
        cell.nodes.forEach((child, i) => {
          if (nodes?.[i]) restoreIds(child, nodes[i]!, writer);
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

function markStory(
  before: DocModel, after: DocModel, original: DocNode[], target: DocxStorySource,
  base: OoxmlPackage | undefined, writer: Writer
) {
  const document = after.metadata.sourcePartNames?.document ?? "word/document.xml";
  const pkg = packageForStory(base, document, partForStory(after, target));
  return markBlocks(
    storyModel(before, original), storyModel(after, target.nodes), pkg, writer
  ).nodes;
}

/** All stories share one revision id space, including changes from earlier authors. */
function* revisionSources(model: DocModel, base?: OoxmlPackage) {
  function* sources(nodes: DocNode[]): Generator<string> {
    for (const node of nodes) {
      if (node.sourceXml) yield node.sourceXml;
      else if (node.type === "table") {
        for (const row of node.rows) for (const cell of row.cells) yield* sources(cell.nodes);
      }
    }
  }
  yield* sources(model.nodes);
  if (model.metadata.sectionPropertiesXml) yield model.metadata.sectionPropertiesXml;
  for (const story of sideStories(model)) yield* sources(story.nodes);
  if (base) for (const part of base.parts.values()) yield part.content;
}

function boxes(model: DocModel) {
  const boxes = new Map<string, DocxStorySource>();
  for (const { story } of indexDocxBlocks(model, "textBox").entries) {
    if (story) boxes.set(story.key, story);
  }
  return boxes;
}

/** Project the text revisions inside a drawing, keeping the containing run unchanged in the diff. */
function reviseTextBoxes(
  before: DocModel, after: DocModel, base: OoxmlPackage | undefined, writer: Writer
) {
  let previous = boxes(before);
  if (!previous.size) return { before, after };
  let current = boxes(after);
  const changed = [...previous].filter(([key, source]) => {
    const target = current.get(key);
    return target && target.nodes !== source.nodes;
  });
  for (const [i, [key]] of changed.entries()) {
    // Updating one box can replace the paragraph that contains another.
    if (i) {
      previous = boxes(before);
      current = boxes(after);
    }
    const source = previous.get(key);
    const target = current.get(key);
    if (!source || !target) throw new Error("Cannot locate a drawing after tracking a neighbouring change.");
    const marked = markStory(before, after, source.nodes, target, base, writer);
    before = updateStory(before, source, marked);
    after = updateStory(after, target, marked);
  }
  return { before, after };
}

/** Produces a model with Word revision markup without changing either input. */
function recordDocxRevisions(
  before: DocModel,
  after: DocModel,
  author: RevisionAuthor = {},
  base?: OoxmlPackage
): DocModel {
  if (before === after) return before;
  const writer = revisionWriter(revisionSources(before, base), author);
  ({ before, after } = reviseTextBoxes(before, after, base, writer));
  const part = after.metadata.sourcePartNames?.document ?? "word/document.xml";
  let marked = before.nodes === after.nodes
    ? after
    : markBlocks(before, after, base, writer, retainedBodyEdits(before, after, base?.parts.get(part)?.content));
  const originals = new Map([...sideStories(before)].map(story =>
    [storyBlockId(story.location.story, story.key, ""), story.nodes]
  ));
  for (const story of sideStories(after)) {
    if (story.location.story === "footnote" && before.metadata.footnotes === after.metadata.footnotes) continue;
    if (story.location.story === "endnote" && before.metadata.endnotes === after.metadata.endnotes) continue;
    const original = originals.get(storyBlockId(story.location.story, story.key, ""));
    if (!original || original === story.nodes) continue;
    const revised = markStory(before, after, original, story, base, writer);
    marked = updateStory(marked, story, revised);
  }
  return marked;
}

function markBlocks(
  before: DocModel,
  after: DocModel,
  base: OoxmlPackage | undefined,
  writer: Writer,
  retained?: ReturnType<typeof retainedBodyEdits>
): DocModel {
  const links = [...new Set([...revisionLinks(before), ...revisionLinks(after)])];
  base = withRevisionLinks(base, after.metadata.sourcePartNames?.document, links);
  const pkg = mapsToWasmPackage(base ?? createMinimalDocxPackage());
  const serialize = (model: DocModel) =>
    wasmModelToDocumentXmlSync(prepareModelForSerialization(retainSourceDrawingXml(model, base)), pkg);
  const partName =
    after.metadata.sourcePartNames?.document ?? "word/document.xml";
  const oldXml = retained?.oldXml ?? serialize(before);
  const newXml = retained?.newXml ?? serialize(after);
  const old = bodyOf(oldXml, before),
    next = bodyOf(newXml, after);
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
  markBlockBreaks(order, writer);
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
    item.changed ? restoreIds(parsed.nodes[i]!, item.node, writer) : item.node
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
  return op.op === "formatText" || op.op === "setParagraphStyle" || op.op === "applyParagraphStyle";
}

/** Reapply only properties to the marked text so earlier revisions keep their identities. */
function recordFormatting(
  marked: DocModel,
  ops: readonly DocxOp[],
  author: RevisionAuthor,
  pkg?: OoxmlPackage
) {
  const result = applyDocxOpsWithSteps(marked, ops, { basePackage: pkg });
  if (!result.ok) throw new Error(result.error.message);
  return recordDocxRevisions(marked, result.model, author, pkg);
}

export interface DocxAgentRevisions {
  subscribe(listener: () => void): () => void;
  version(): number;
  readonly pending: boolean;
  /** Pending proposals that cannot be included in a download until accepted. */
  readonly requiresAcceptance?: boolean;
  stage(
    proposal: DocxProposal,
    author?: RevisionAuthor,
    policy?: DocxLossPolicy
  ): void;
  clear(): void;
  /** Ready for export, with pending changes only where native review is possible. */
  project(model: DocModel): DocModel;
  /** Read-only rendering, including changes that require in-app approval. */
  preview?(model: DocModel): DocModel;
  workingCopy(model: DocModel, author: RevisionAuthor): DocModel;
  preserveWorkingCopy?(before: DocModel, after: DocModel, author: RevisionAuthor): void;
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
  const cache = new Map<boolean, { model: DocModel; projected: DocModel }>();
  function notify() {
    cache.clear();
    version++;
    for (const listener of [...listeners]) listener();
  }
  function hasDirectProposals() {
    for (const proposal of proposals.keys()) {
      if (requiresAcceptance(proposal.ops)) return true;
    }
    return false;
  }

  function project(model: DocModel, preview: boolean): DocModel {
    if (!proposals.size) return model;
    const cached = cache.get(preview);
    if (cached?.model === model) return cached.projected;
    const pkg = getPackage?.();
    let base = model;
    let clean = model;
    let author: RevisionAuthor | undefined;
    let beforeFormatting: DocModel | undefined;
    let tail: DocxOp[] = [];
    function flush() {
      if (author) {
        base = beforeFormatting && beforeFormatting !== base
          ? recordFormatting(recordDocxRevisions(base, beforeFormatting, author, pkg), tail, author, pkg)
          : recordDocxRevisions(base, clean, author, pkg);
        clean = base;
      }
      author = undefined;
      beforeFormatting = undefined;
      tail = [];
    }
    for (const [proposal, entry] of proposals) {
      // Keep a proposal atomic. Later edits can depend on earlier direct edits.
      const direct = requiresAcceptance(proposal.ops);
      if (direct && !preview) continue;
      if (direct || (author && (author.author !== entry.author.author ||
        (entry.explicitDate && author.date !== entry.explicitDate)))) flush();
      if (!direct) author ??= entry.author;
      const reviewed = proposal.getSnapshot().edits;
      let index = 0;
      let conflict = false;
      const outcome = applyDocxOpsWithSteps(
        clean,
        proposal.ops,
        { ...entry.policy, basePackage: pkg },
        (op, before, after, result) => {
          if (!matchesReview(describeEdit(op, before, after, result), reviewed[index++]!))
            conflict = true;
          if (direct) return;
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
          "Cannot include pending edits. " + outcome.error.message
        );
      if (conflict)
        throw new Error(
          "Pending edits overlap changes to the document. Review or discard the conflicting proposal before downloading."
        );
      clean = outcome.model;
      if (direct) base = clean;
    }
    flush();
    cache.set(preview, { model, projected: base });
    return base;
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
    preserveWorkingCopy(before, after, author) {
      const entry = earlier(before, author);
      if (!entry || before === after || before.nodes.length !== after.nodes.length) return;

      // Carry independent edits into both sides of the diff. If a change
      // overlaps a revision, the marked document becomes the new baseline.
      const metadataChanged = before.metadata !== after.metadata;
      if (metadataChanged && (!sameValue(before.metadata, entry.base.metadata) ||
          !sameValue(before.metadata, entry.clean.metadata))) return;
      const replacements = new Map<DocNode, DocNode>();
      if (before.nodes !== after.nodes) {
        for (const [i, node] of before.nodes.entries()) {
          const next = after.nodes[i]!;
          if (node === next) continue;
          if (node.blockId !== next.blockId) return;
          replacements.set(node, next);
        }
      }
      function update(model: DocModel) {
        let remaining = replacements.size;
        const nodes = remaining ? model.nodes.map(node => {
          const next = replacements.get(node);
          if (next) remaining--;
          return next ?? node;
        }) : model.nodes;
        if (remaining === 0) return { ...model, nodes, metadata: metadataChanged ? after.metadata : model.metadata };
      }
      const base = update(entry.base);
      const clean = update(entry.clean);
      if (base && clean) history.set(after, { ...entry, base, clean });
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
      if (clean.metadata === target.metadata && clean.nodes.length === target.nodes.length &&
          clean.nodes.every((node, i) => node === target.nodes[i])) {
        return base;
      }
      const marked = recordDocxRevisions(entry.base, clean, entry.author, getPackage?.());
      history.set(marked, { ...entry, clean });
      return marked;
    },
    record(before, after, author, ops) {
      if (ops && requiresAcceptance(ops)) {
        throw new Error("These edits need approval before they can be added to the document.");
      }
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
    get requiresAcceptance() {
      return hasDirectProposals();
    },
    project(model) {
      return project(model, false);
    },
    preview(model) {
      return project(model, hasDirectProposals());
    },
  };
}
