import type {
  DocModel,
  DocNode,
  DocumentSection,
  ParagraphNode,
  TableNode,
} from "@extend-ai/react-docx-doc-model";
import { extractDocumentReviewSync, notesInReferenceOrder, scanBalancedXml } from "@extend-ai/react-docx-doc-model";
import {
  findDocxBlock,
  indexDocxBlocks,
  storyOfBlock,
  type DocxBlockEntry,
  type DocxBlockIndex,
  type DocxStorySource,
} from "./blocks";
import { getSections, withSections } from "./layout-ops";
import { sectionMarkup } from "./header-ops";
import { updateStory } from "./stories";
import { paragraphText } from "./text";
import type { DocxBlockId } from "./types";

export interface DocxBlockDiff {
  /** Blocks in both documents whose content, formatting or anchored settings differ. */
  changed: DocxBlockId[];
  /** Blocks only the second document has. */
  created: DocxBlockId[];
  /** Blocks only the first document has. */
  removed: DocxBlockId[];
}

/** Compare native values without encoding embedded media as strings. */
export function sameValue(left: unknown, right: unknown): boolean {
  if (left === right) return true;
  if (!left || !right || typeof left !== "object" || typeof right !== "object") return false;
  if (left instanceof Uint8Array || right instanceof Uint8Array) {
    if (!(left instanceof Uint8Array && right instanceof Uint8Array) || left.length !== right.length) return false;
    for (let i = 0; i < left.length; i++) if (left[i] !== right[i]) return false;
    return true;
  }
  if (Array.isArray(left) || Array.isArray(right)) {
    return Array.isArray(left) && Array.isArray(right) && left.length === right.length &&
      left.every((item, i) => sameValue(item, right[i]));
  }
  const a = left as Record<string, unknown>;
  const b = right as Record<string, unknown>;
  for (const key of Object.keys(a)) if (!sameValue(a[key], b[key])) return false;
  for (const key of Object.keys(b)) if (b[key] !== undefined && !Object.hasOwn(a, key)) return false;
  return true;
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
  // Original text markup is authoritative. A picture can change independently
  // when its relationship id stays the same and the embedded bytes change.
  return (
    (before.sourceXml !== undefined &&
      !before.children.some(child => child.type === "image") &&
      !after.children.some(child => child.type === "image")) ||
    (sameValue(before.children, after.children) && sameValue(before.style, after.style))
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

/** Accepting a table revision can leave the effective style and all visible rows unchanged. */
function tableRevisions(source = "") {
  if (!/<w:(?:tblPrChange|tblGridChange|trPrChange|tcPrChange|cellIns|cellDel|cellMerge|ins|del)\b/.test(source)) return [];
  const revisions: string[] = [];
  const properties = new Set<number>();
  let skipUntil = 0;
  for (const element of scanBalancedXml(source).elements) {
    if (element.start < skipUntil) continue;
    if (element.tagName === "w:tbl" && element.parentStart !== undefined) {
      skipUntil = element.end;
    } else if (/^w:(?:tblPr|tblGrid|trPr|tcPr)$/.test(element.tagName)) {
      properties.add(element.start);
    } else if (properties.has(element.parentStart ?? -1) &&
        /^w:(?:tblPrChange|tblGridChange|trPrChange|tcPrChange|cellIns|cellDel|cellMerge|ins|del)$/.test(element.tagName)) {
      revisions.push(source.slice(element.start, element.end));
    }
  }
  return revisions;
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
    after.type === "table" && sameValue(tableFrame(before), tableFrame(after)) &&
      (before.sourceXml === after.sourceXml || sameValue(tableRevisions(before.sourceXml), tableRevisions(after.sourceXml)))
  );
}

/** Replies share their thread's anchors even if they have no range of their own. */
function commentChanges(before: DocModel, after: DocModel) {
  const changed = new Map<number, Set<string>>();
  const earlier = before.metadata.comments ?? [];
  const later = after.metadata.comments ?? [];
  if (earlier === later || (!earlier.length && !later.length)) return changed;
  const old = new Map(earlier.map(c => [c.id, c]));
  const fresh = new Map(later.map(c => [c.id, c]));
  for (const id of new Set([...old.keys(), ...fresh.keys()])) {
    if (!sameValue(old.get(id), fresh.get(id))) changed.set(id, new Set());
  }
  if (!changed.size) return changed;
  for (const model of [before, after]) {
    if (!model.metadata.comments?.length) continue;
    const comments = new Map(extractDocumentReviewSync(model).comments.map(c => [c.id, c]));
    for (const [id, blocks] of changed) {
      const seen = new Set<number>();
      let current = comments.get(id);
      while (current && !seen.has(current.id)) {
        seen.add(current.id);
        for (const target of current.targets) blocks.add(target.nodeId);
        if (current.reference) blocks.add(current.reference.nodeId);
        current = current.parentId == null ? undefined : comments.get(current.parentId);
      }
    }
  }
  return changed;
}

function differentHeaders(before: DocModel, after: DocModel) {
  return !!before.metadata.compatibility?.evenAndOddHeaders !== !!after.metadata.compatibility?.evenAndOddHeaders;
}

function layoutMayDiffer(before: DocModel, after: DocModel) {
  return before.metadata.sections !== after.metadata.sections ||
    before.metadata.sectionPropertiesXml !== after.metadata.sectionPropertiesXml ||
    differentHeaders(before, after);
}

/** The closing paragraph is stable across insertions and deletions inside a section. */
function sectionEnds(model: DocModel) {
  const sections = getSections(model);
  return new Map(sections.map((section, i) => {
    const next = sections[i + 1];
    const end = next && model.nodes[next.startNodeIndex - 1]?.blockId;
    return [end, section];
  }));
}

function sameLayout(before: DocumentSection, after: DocumentSection) {
  if (before === after) return true;
  if (before.sectionPropertiesXml !== after.sectionPropertiesXml) return false;
  for (const key of ["headerSections", "footerSections"] as const) {
    const other = after[key];
    if (before[key].length !== other.length || before[key].some((part, i) =>
      part.partName !== other[i]?.partName || part.referenceType !== other[i]?.referenceType)) return false;
  }
  return true;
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
  const from = indexDocxBlocks(before, "all");
  const to = indexDocxBlocks(after, "all");
  const changed = new Set<string>();
  for (const blocks of commentChanges(before, after).values()) {
    for (const id of blocks) changed.add(id);
  }
  if (layoutMayDiffer(before, after)) {
    const previous = sectionEnds(before);
    const oddEven = differentHeaders(before, after);
    for (const [end, section] of sectionEnds(after)) {
      const old = previous.get(end);
      if (oddEven || (old && !sameLayout(old, section))) {
        const start = after.nodes[section.startNodeIndex]?.blockId;
        if (start) changed.add(start);
      }
    }
  }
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
    } else if (changed.has(entry.id) || !sameBlock(earlier.node, entry.node)) {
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

function restoreComments(model: DocModel, base: DocModel, selected: Set<string>) {
  const ids = new Set<number>();
  for (const [id, anchors] of commentChanges(base, model)) {
    if ([...anchors].some(anchor => selected.has(anchor))) ids.add(id);
  }
  if (!ids.size) return model;
  const earlier = base.metadata.comments ?? [];
  const later = model.metadata.comments ?? [];
  const comments = earlier.filter(c => ids.has(c.id));
  const untouched = later.filter(c => !ids.has(c.id));
  const order = new Map(earlier.map((comment, i) => [comment.id, i]));
  const all = [...comments, ...untouched].sort((a, b) =>
    (order.get(a.id) ?? earlier.length) - (order.get(b.id) ?? earlier.length));
  const merge = (key: "editedIds" | "deletedIds") => [
    ...(model.metadata.commentEdits?.[key] ?? []).filter(id => !ids.has(id)),
    ...(base.metadata.commentEdits?.[key] ?? []).filter(id => ids.has(id)),
  ];
  const editedIds = merge("editedIds");
  const deletedIds = merge("deletedIds");
  const commentEdits = editedIds.length || deletedIds.length ? { editedIds, deletedIds } : undefined;
  return { ...model, metadata: { ...model.metadata, comments: all, commentEdits } };
}

type StoryEdit = { source: DocxStorySource; ids: string[] };

/** A note and its references are inseparable on creation and deletion. */
function restoreNoteLinks(
  model: DocModel, base: DocModel, body: Set<string>, stories: StoryEdit[],
  from: DocxBlockIndex, to: DocxBlockIndex
) {
  for (const kind of ["footnote", "endnote"] as const) {
    const key = kind === "footnote" ? "footnotes" : "endnotes";
    if (base.metadata[key] === model.metadata[key]) continue;
    const old = new Map(base.metadata[key]?.map(note => [note.id, note]));
    const notes = new Map(model.metadata[key]?.map(note => [note.id, note]));
    const missing = new Set([...old.keys(), ...notes.keys()].filter(id => old.has(id) !== notes.has(id)));
    if (!missing.size) continue;
    const selected = new Set(stories.filter(edit => edit.source.location.story === kind)
      .map(edit => edit.source.location.noteId!));
    const anchors = new Map<number, Set<string>>();
    for (const index of [from, to]) {
      for (const { id, node, story } of index.entries) {
        if (story || node.type !== "paragraph") continue;
        for (const run of node.children) {
          const ref = run.type === "text" && run.noteReference;
          if (!ref || ref.kind !== kind || !missing.has(ref.id)) continue;
          if (!anchors.has(ref.id)) anchors.set(ref.id, new Set());
          anchors.get(ref.id)!.add(id);
          if (selected.has(ref.id)) body.add(id);
        }
      }
    }
    const restored = new Set<number>();
    for (const [id, blocks] of anchors) {
      if (![...blocks].some(block => body.has(block))) continue;
      for (const block of blocks) body.add(block);
      const previous = old.get(id);
      if (previous) notes.set(id, previous);
      else notes.delete(id);
      restored.add(id);
    }
    if (restored.size) {
      const deletedNoteIds = { ...model.metadata.deletedNoteIds };
      const deleted = [
        ...(deletedNoteIds[kind] ?? []).filter(id => !restored.has(id)),
        ...(base.metadata.deletedNoteIds?.[kind] ?? []).filter(id => restored.has(id)),
      ];
      if (deleted.length) deletedNoteIds[kind] = deleted;
      else delete deletedNoteIds[kind];
      model = { ...model, metadata: { ...model.metadata, [key]: [...notes.values()],
        deletedNoteIds: Object.keys(deletedNoteIds).length ? deletedNoteIds : undefined } };
    }
  }
  return model;
}

/** A story-only discard should leave a later layout change or a different variant untouched. */
function restoreReferences(before: DocumentSection, after: DocumentSection, parts: Set<string>) {
  const next = { ...after };
  for (const type of ["header", "footer"] as const) {
    const key = type === "header" ? "headerSections" : "footerSections";
    const variants = new Set([...before[key], ...after[key]].filter(part => parts.has(part.partName))
      .map(part => part.referenceType ?? "default"));
    for (const variant of variants) {
      const matches = (part: DocumentSection["headerSections"][number]) => (part.referenceType ?? "default") === variant;
      const previous = before[key].find(matches);
      if (previous?.partName === after[key].find(matches)?.partName) continue;
      const reference = sectionMarkup(before, type, variant).id;
      next[key] = next[key].filter(part => !matches(part));
      if (previous) next[key].push(previous);
      const clearFirst = variant === "first" && !before.sectionPropertiesXml?.includes("<w:titlePg") &&
        ![...next.headerSections, ...next.footerSections].some(part => part.referenceType === "first");
      next.sectionPropertiesXml = sectionMarkup(next, type, variant).update(reference ?? null, clearFirst ? false : undefined);
    }
  }
  return next;
}

function restoreLayout(model: DocModel, base: DocModel, body: Set<string>, stories: StoryEdit[]) {
  if (!layoutMayDiffer(model, base)) return model;
  const parts = new Set(stories.filter(({ source }) =>
    source.location.story === "header" || source.location.story === "footer").map(edit => edit.source.key));
  const from = sectionEnds(base);
  const to = sectionEnds(model);
  const selected = new Set<string | undefined>();
  const linksOnly = new Set<string | undefined>();
  let restoreEven = false;
  for (const [doc, sections] of [[base, from], [model, to]] as const) {
    const keys = [...sections.keys()];
    for (const [index, end] of keys.entries()) {
      const section = sections.get(end)!;
      const start = doc.nodes[section.startNodeIndex]?.blockId;
      const other = (sections === from ? to : from).get(end);
      const changedParts = [...section.headerSections, ...section.footerSections].filter(part =>
        parts.has(part.partName) && !other?.headerSections.some(p => p.partName === part.partName) &&
        !other?.footerSections.some(p => p.partName === part.partName));
      const selectedByBody = body.has(start ?? "") || body.has(end ?? "");
      if (!selectedByBody && !changedParts.length) continue;
      if (selectedByBody) linksOnly.delete(end);
      else if (!selected.has(end)) linksOnly.add(end);
      if (differentHeaders(model, base) && (selectedByBody || changedParts.some(part => part.referenceType === "even"))) {
        restoreEven = true;
      }
      if (from.has(end) !== to.has(end)) {
        if (end && !body.has(end)) continue;
        // An inserted or removed boundary also changes the section that follows it.
        selected.add(keys[index + 1]);
      }
      selected.add(end);
    }
  }
  if (!selected.size) return model;
  const positions = new Map(model.nodes.map((node, i) => [node.blockId, i]));
  positions.set(undefined, model.nodes.length);
  const allParts = new Map([...model.metadata.headerSections, ...model.metadata.footerSections]
    .map(part => [part.partName, part]));
  const reset = new Set<string>();
  let changed = false;
  for (const end of selected) {
    const original = from.get(end);
    const now = to.get(end);
    const old = original && now && linksOnly.has(end) ? restoreReferences(original, now, parts) : original;
    if (!positions.has(end) || (old && now && sameLayout(old, now))) continue;
    changed = true;
    for (const part of [...(old?.headerSections ?? []), ...(old?.footerSections ?? []),
      ...(now?.headerSections ?? []), ...(now?.footerSections ?? [])]) reset.add(part.partName);
    if (!old) to.delete(end);
    else {
      const restore = (parts: DocumentSection["headerSections"]) =>
        parts.map(part => ({ ...part, nodes: allParts.get(part.partName)?.nodes ?? part.nodes }));
      to.set(end, { ...old, headerSections: restore(old.headerSections), footerSections: restore(old.footerSections) });
    }
  }
  if (changed) {
    let startNodeIndex = 0;
    const sections = [...to].sort(([a], [b]) => positions.get(a)! - positions.get(b)!)
      .map(([id, section]) => {
        const result = { ...section, startNodeIndex };
        startNodeIndex = positions.get(id)! + 1;
        return result;
      });
    const updated = withSections(model, sections);
    const remaining = new Set([...updated.metadata.headerSections, ...updated.metadata.footerSections]
      .map(part => part.partName));
    for (const name of reset) if (remaining.has(name) === allParts.has(name)) reset.delete(name);
    if (reset.size) {
      const edits = [
        ...(model.metadata.headerFooterEdits ?? []).filter(edit => !reset.has(edit.partName)),
        ...(base.metadata.headerFooterEdits ?? []).filter(edit => reset.has(edit.partName)),
      ];
      updated.metadata.headerFooterEdits = edits.length ? edits : undefined;
    }
    model = updated;
  }
  if (restoreEven) {
    const compatibility = { ...model.metadata.compatibility, evenAndOddHeaders: base.metadata.compatibility?.evenAndOddHeaders };
    model = { ...model, metadata: { ...model.metadata, compatibility } };
  }
  return model;
}

function restoreStory(model: DocModel, base: DocModel, { source, ids }: StoryEdit) {
  const story = source.location.story;
  const find = (doc: DocModel) => indexDocxBlocks(doc, story).entries
    .find(entry => entry.story?.key === source.key)?.story;
  const before = find(base);
  const after = find(model);
  if (!before || !after || before.nodes === after.nodes) return model;
  const local = (doc: DocModel, nodes: DocNode[]) => ({
    ...doc, nodes, metadata: { ...doc.metadata, sections: undefined },
  });
  const { nodes } = revertBodyBlocks(local(model, after.nodes), local(base, before.nodes), ids);
  if (nodes === after.nodes || !nodes.length) return model;
  const restored = updateStory(model, after, nodes);
  if ((story === "footnote" || story === "endnote") && nodes.length === before.nodes.length &&
      nodes.every((node, i) => node === before.nodes[i])) {
    const key = story === "footnote" ? "footnotes" : "endnotes";
    const old = base.metadata[key]?.find(note => note.id === source.location.noteId);
    if (old) restored.metadata[key] = restored.metadata[key]?.map(note => note.id === old.id ? old : note);
  }
  return restored;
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
  if (current.metadata === base.metadata && !ids.some(storyOfBlock)) return revertBodyBlocks(current, base, ids);
  const from = indexDocxBlocks(base, "all");
  const to = indexDocxBlocks(current, "all");
  const body = new Set<string>();
  const groups = new Map<string, StoryEdit>();
  for (const id of ids) {
    const entry = findDocxBlock(to, id) ?? findDocxBlock(from, id);
    if (!entry) continue;
    const source = entry.story;
    if (!source) body.add(entry.id);
    else if (entry.node.blockId) {
      const key = source.location.story + "/" + source.key;
      if (!groups.has(key)) groups.set(key, { source, ids: [] });
      groups.get(key)!.ids.push(entry.node.blockId);
    }
  }
  if (!body.size && !groups.size) return current;
  const stories = [...groups.values()];
  let model = restoreNoteLinks(current, base, body, stories, from, to);
  model = restoreComments(model, base, body);
  model = restoreLayout(model, base, body, stories);
  if (body.size) model = revertBodyBlocks(model, base, [...body]);
  for (const kind of ["footnote", "endnote"] as const) {
    const key = kind === "footnote" ? "footnotes" : "endnotes";
    const notes = model.metadata[key];
    if (notes && notes !== current.metadata[key]) {
      model = { ...model, metadata: { ...model.metadata, [key]: notesInReferenceOrder(model.nodes, kind, notes) } };
    }
  }
  for (const story of stories) model = restoreStory(model, base, story);
  return model;
}

function revertBodyBlocks(
  current: DocModel,
  base: DocModel,
  ids: readonly DocxBlockId[]
): DocModel {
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
