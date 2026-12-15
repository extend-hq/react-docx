import {
  allocateBlockId,
  escapeXmlText,
  notesInReferenceOrder,
  xmlAttribute,
  type DocModel,
  type DocNode,
  type ParagraphNode,
  type TextRunNode,
} from "@extend-ai/react-docx-doc-model";
import { currentParagraphXml, provenanceOf, replaceTableCellParagraph } from "@extend-ai/react-docx-editor-ops";
import {
  indexDocxBlocks,
  localStoryBlockId,
  storyBlockId,
  type DocxBlockEntry,
  type DocxBlockIndex,
} from "./blocks";
import {
  blockId, invalid, isRecord, materializeParagraph, OpFailure, parseQuote, quoteTarget, refuseLoss,
  type DocxApplyOpsOptions, type OpDefinition, type Step,
} from "./op-core";
import { protectedKindsInParagraph, protectedKindsInTableFrame, protectedTableContents } from "./protect";
import { inside, visibleRuns, xmlTree } from "./revision-xml";
import { paragraphText } from "./text";
import type { JsonSchema } from "./tool";
import type { DocxBlockTarget } from "./types";

type Reference = NonNullable<TextRunNode["noteReference"]>;
export type Op =
  | (DocxBlockTarget & {
      op: "insertNote";
      note: { kind: Reference["kind"]; id?: number; position?: "before" | "after" };
      text?: string;
      ids?: string[];
    })
  | { op: "deleteNote"; note: Reference };

const properties = (insert: boolean): Record<string, JsonSchema> => ({
  note: {
    type: "object",
    properties: {
      kind: { type: "string", enum: ["footnote", "endnote"] },
      ...(insert
        ? { id: { type: "integer", description: "Reference an existing note instead of creating one. Omit text." }, position: { type: "string", enum: ["before", "after"] } }
        : { id: { type: "integer", description: "Existing noteId from the note story." } }),
    },
    additionalProperties: false,
  },
});
export const definitions: Record<Op["op"], OpDefinition> = {
  insertNote: {
    label: "Insert footnote or endnote",
    fields: ["block", "find", "occurrence", "note", "text"],
    properties: properties(true),
    help: "Give note.kind and either text for a new note or note.id to reuse an existing note without text. Place the numbered reference after find or at paragraph end. Set note.position to before for the start instead. Newlines separate note paragraphs.",
  },
  deleteNote: {
    label: "Remove footnote or endnote",
    fields: ["note"],
    properties: properties(false),
    help: "Remove the note and its references. Give note.kind and note.id from the note story's noteId.",
  },
};

export function parse(value: Record<string, unknown>): Op {
  if (!isRecord(value.note)) throw invalid("Provide a note object.");
  const note = value.note;
  const { kind, id, position } = note;
  if (kind !== "footnote" && kind !== "endnote") throw invalid("Use footnote or endnote for note.kind.");
  const allowed = value.op === "deleteNote" ? "id" : "position";
  for (const key of Object.keys(note)) {
    if (key !== "kind" && key !== allowed && key !== "id" && note[key] != null) throw invalid("Unexpected note option " + key);
  }
  if (value.op === "deleteNote") {
    if (typeof id !== "number" || !Number.isSafeInteger(id) || id < 0)
      throw invalid("Use the numeric note.id from a note story.");
    return { op: value.op, note: { kind, id } };
  }
  if (position != null && position !== "before" && position !== "after")
    throw invalid("Place the reference before or after the target.");
  if (value.find == null && value.occurrence != null) throw invalid("Use occurrence only with find.");
  if (id != null) {
    if (typeof id !== "number" || !Number.isSafeInteger(id) || id < 0 || value.text != null || value.ids != null)
      throw invalid("Use an existing numeric note.id without text or new paragraph ids.");
    return {
      op: "insertNote",
      note: { kind, id, ...(position && { position }) },
      ...(value.find == null ? { block: blockId(value, "block", true) } : parseQuote(value)),
    };
  }
  if (typeof value.text !== "string" || !value.text.trim() ||
      /[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u.test(value.text))
    throw invalid("Supply nonempty Word text for the note.");
  const text = value.text.replace(/\r\n?/g, "\n");
  const ids = value.ids;
  if (ids != null && (!Array.isArray(ids) || ids.length !== text.split("\n").length ||
      ids.some((id) => !id || typeof id !== "string") || new Set(ids).size !== ids.length))
    throw invalid("Supply one distinct block id per note paragraph.");
  return {
    op: "insertNote",
    note: { kind, ...(position && { position }) },
    text,
    ...(Array.isArray(ids) && { ids }),
    ...(value.find == null ? { block: blockId(value, "block", true) } : parseQuote(value)),
  };
}

function unsafe(p: ParagraphNode) {
  return new OpFailure("unsupported_target", "This note reference would disturb embedded markup.", { block: p.blockId });
}

function insertMarker(xml: string, p: ParagraphNode, offset: number, before: boolean, ref: Reference) {
  const tree = xmlTree(xml);
  const marker = `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${ref.kind}Reference w:id="${ref.id}"/></w:r>`;
  const text = paragraphText(p);
  if (offset === text.length && !before) return inside(tree.root, tree.inner(tree.root) + marker);
  if (offset === 0 && before) {
    const props = tree.children(tree.root).find((el) => el.tagName === "w:pPr");
    const content = tree.inner(tree.root);
    const at = props ? props.end - tree.root.openEnd : 0;
    return inside(tree.root, content.slice(0, at) + marker + content.slice(at));
  }
  const visible = visibleRuns(tree);
  const anchor = before ? offset : offset - 1;
  const run = visible.runs.find((r) => r.start <= anchor && anchor < r.end);
  if (visible.text !== text || !run) throw unsafe(p);
  const link = run.link;
  if ((link && link.parentStart !== tree.root.start) || run.el.parentStart !== (link ?? tree.root).start)
    throw unsafe(p);
  let left = "", right = "", cursor = run.start;
  for (const part of run.parts) {
    const end = cursor + part.text.length;
    if (end <= offset) left += tree.raw(part.el);
    else if (cursor >= offset) right += tree.raw(part.el);
    else {
      if (part.el.tagName !== "w:t") throw unsafe(p);
      const span = (value: string) => `<w:t xml:space="preserve">${escapeXmlText(value)}</w:t>`;
      left += span(part.text.slice(0, offset - cursor));
      right += span(part.text.slice(offset - cursor));
    }
    cursor = end;
  }
  const copy = (value: string) => value && inside(run.el, (run.properties ? tree.raw(run.properties) : "") + value);
  if (link) {
    const preceding = xml.slice(link.openEnd, run.el.start) + copy(left);
    const following = copy(right) + xml.slice(run.el.end, link.closeStart);
    return xml.slice(0, link.start) + (preceding && inside(link, preceding)) + marker +
      (following && inside(link, following)) + xml.slice(link.end);
  }
  return xml.slice(0, run.el.start) + copy(left) + marker + copy(right) + xml.slice(run.el.end);
}

function removeMarker(xml: string, p: ParagraphNode, ref: Reference, expected: number) {
  const tree = xmlTree(xml);
  let count = 0;
  let out = "", cursor = 0;
  for (const el of tree.elements) {
    if (el.tagName !== `w:${ref.kind}Reference` || Number(xmlAttribute(el.openTag, "w:id")) !== ref.id) continue;
    if (/^(?:1|true|on)$/.test(xmlAttribute(el.openTag, "w:customMarkFollows") ?? "")) throw unsafe(p);
    const run = tree.elements.find((r) => r.start === el.parentStart);
    if (run?.tagName !== "w:r" || run.parentStart !== tree.root.start) throw unsafe(p);
    const remove = tree.children(run).every((c) => c === el || c.tagName === "w:rPr") ? run : el;
    out += xml.slice(cursor, remove.start);
    cursor = remove.end;
    count++;
  }
  if (count !== expected) throw unsafe(p);
  return out + xml.slice(cursor);
}

function changeReference(
  model: DocModel, entry: DocxBlockEntry, ref: Reference, options: DocxApplyOpsOptions, index: DocxBlockIndex,
  insert?: { offset: number; before: boolean }
): DocModel {
  const p = entry.node;
  if (p.type !== "paragraph") throw invalid("Use a paragraph for the note reference.");
  let xml = p.sourceXml && (currentParagraphXml(p) ?? materializeParagraph(model, p));
  const children = p.children.slice();
  const positions: { at: number; delta: number }[] = [];
  if (insert) {
    const { offset, before } = insert;
    if (offset && paragraphText(p).codePointAt(offset - 1)! > 0xffff)
      throw invalid("The note would split a Unicode character.");
    if (xml) xml = insertMarker(xml, p, offset, before, ref);
    const marker: TextRunNode = { type: "text", text: "", style: { verticalAlign: "superscript" }, noteReference: ref };
    if (before && offset === 0) {
      children.unshift(marker);
      positions.push({ at: 0, delta: 1 });
    } else if (!before && offset === paragraphText(p).length) {
      children.push(marker);
    } else {
      let cursor = 0;
      for (const [at, child] of children.entries()) {
        const end = cursor + paragraphText({ ...p, children: [child] }).length;
        const anchor = before ? offset : offset - 1;
        if (cursor <= anchor && anchor < end) {
          if (child.type !== "text" || child.fieldInstruction || child.noteReference) throw unsafe(p);
          const left = child.text.slice(0, offset - cursor);
          const right = child.text.slice(offset - cursor);
          const parts = [...(left ? [{ ...child, text: left }] : []), marker, ...(right ? [{ ...child, text: right }] : [])];
          children.splice(at, 1, ...parts);
          positions.push({ at, delta: parts.length - 1 });
          break;
        }
        cursor = end;
      }
      if (!positions.length) throw unsafe(p);
    }
  } else {
    for (let at = children.length - 1; at >= 0; at--) {
      const child = children[at]!;
      if (child.type !== "text" || child.noteReference?.kind !== ref.kind || child.noteReference.id !== ref.id) continue;
      if (child.text) throw unsafe(p);
      children.splice(at, 1);
      positions.push({ at, delta: -1 });
    }
    if (xml) xml = removeMarker(xml, p, ref, positions.length);
    if (!children.length) children.push({ type: "text", text: "" });
  }
  const { bookmarks } = p;
  const paragraph: ParagraphNode = {
    ...p, children, sourceXml: xml, sourceTextPatch: undefined,
    sourceRunProvenance: xml ? provenanceOf(children.filter((child) => child.type === "text")) : undefined,
    ...(bookmarks && { bookmarks: bookmarks.map((mark) => ({
      ...mark,
      childIndex: positions.reduce((i, change) => i > change.at ? i + change.delta : i, mark.childIndex),
    })) }),
  };
  if (entry.cellPath) {
    const { rowIndex, cellIndex } = entry.cellPath;
    const next = replaceTableCellParagraph(model, entry.bodyIndex, rowIndex, cellIndex, p, paragraph, {
      matchByPosition: true,
      onDiscardSource(table) {
        const lost = protectedKindsInTableFrame(table);
        if (table.reviewRows?.length) lost.push("trackedChange");
        refuseLoss(lost, options, index, entry);
      },
    });
    if (next === model) throw unsafe(p);
    return next;
  }
  const nodes = model.nodes.slice();
  nodes[entry.bodyIndex] = paragraph;
  return { ...model, nodes };
}

/** Keep a structural deletion from silently detaching the last reference to a note. */
export function guardNoteReferences(before: DocModel, step: Step) {
  const { model, result } = step;
  if (!result.removed.length || result.op === "deleteNote" || before.nodes === model.nodes ||
      (!model.metadata.footnotes?.length && !model.metadata.endnotes?.length)) return;
  const remaining = new Set<string>();
  function visit(nodes: DocNode[], check: boolean) {
    for (const node of nodes) {
      if (node.type === "table") {
        for (const row of node.rows) for (const cell of row.cells) visit(cell.nodes, check);
        continue;
      }
      for (const child of node.children) {
        if (child.type !== "text" || !child.noteReference) continue;
        const { kind, id } = child.noteReference;
        const key = kind + "/" + id;
        if (!check) remaining.add(key);
        else if (!remaining.has(key) && model.metadata[`${kind}s`]?.some((note) => note.id === id))
          throw new OpFailure("unsupported_target",
            `This would detach ${kind} ${id}. Remove it with deleteNote before deleting the block.`,
            { block: node.blockId });
      }
    }
  }
  visit(model.nodes, false);
  visit(before.nodes, true);
}

export function apply(model: DocModel, op: Op, options: DocxApplyOpsOptions): Step {
  const { kind } = op.note;
  const key = `${kind}s` as const;
  const notes = model.metadata[key] ?? [];
  const deleted = model.metadata.deletedNoteIds?.[kind] ?? [];
  const index = indexDocxBlocks(model);
  const refs = new Map<number, Set<DocxBlockEntry>>();
  for (const entry of index.entries) {
    if (entry.node.type !== "paragraph") continue;
    for (const child of entry.node.children) {
      if (child.type !== "text" || child.noteReference?.kind !== kind) continue;
      const { id } = child.noteReference;
      if (!refs.has(id)) refs.set(id, new Set());
      refs.get(id)!.add(entry);
    }
  }
  if (op.op === "insertNote") {
    const { entry, located } = quoteTarget(model, op, index);
    if (op.note.id !== undefined) {
      const id = op.note.id;
      if (!notes.some(note => note.id === id) || deleted.includes(id))
        throw new OpFailure("block_not_found", "No matching note. Read the note story again.");
      const before = op.note.position === "before";
      const next = changeReference(model, entry, { kind, id }, options, index, { before, offset: before ? located.start : located.end });
      return {
        model: { ...next, metadata: { ...next.metadata, [key]: notesInReferenceOrder(next.nodes, kind, notes) } },
        result: { op: op.op, changed: [entry.id], created: [], removed: [] },
      };
    }
    if (!op.text) throw invalid("Supply text for a new note.");
    const used = new Set([...refs.keys(), ...notes.map((note) => note.id), ...deleted]);
    let id = 1;
    for (const existing of used) {
      if (existing >= id && existing < 0x7fffffff) id = existing + 1;
    }
    while (used.has(id)) id++;
    const before = op.note.position === "before";
    const next = changeReference(model, entry, { kind, id }, options, index, { before, offset: before ? located.start : located.end });
    const nodes = op.text.split("\n").map((text, i): ParagraphNode => {
      const pinned = op.ids?.[i];
      const local = pinned ? localStoryBlockId(kind, String(id), pinned) : allocateBlockId();
      if (!local) throw invalid("The note id has changed. Read the document and try again.");
      return { type: "paragraph", blockId: local, children: [{ type: "text", text }] };
    });
    const created = nodes.map((node) => storyBlockId(kind, String(id), node.blockId!));
    const updated = notesInReferenceOrder(next.nodes, kind, [...notes, { id, nodes, text: op.text, edited: true }]);
    return {
      model: { ...next, metadata: { ...next.metadata, [key]: updated } },
      result: { op: op.op, changed: [entry.id], created, removed: [] },
    };
  }
  const { id } = op.note;
  const anchors = refs.get(id);
  if (!anchors || !notes.some((note) => note.id === id))
    throw new OpFailure("block_not_found", "No matching note and body reference. Read the note story again.");
  const story = indexDocxBlocks(model, kind);
  const removed: string[] = [];
  for (const entry of story.entries) {
    if (entry.story?.location.noteId !== id) continue;
    removed.push(entry.id);
    if (!entry.depth) {
      const lost = entry.node.type === "paragraph" ? protectedKindsInParagraph(entry.node) : protectedTableContents(entry.node);
      refuseLoss(lost, options, story, entry);
    }
  }
  for (const anchor of anchors) model = changeReference(model, anchor, op.note, options, index);
  return {
    model: {
      ...model,
      metadata: {
        ...model.metadata,
        [key]: notes.filter((note) => note.id !== id),
        deletedNoteIds: { ...model.metadata.deletedNoteIds, [kind]: [...deleted, id] },
      },
    },
    result: { op: op.op, changed: [...anchors].map((entry) => entry.id), created: [], removed },
  };
}
