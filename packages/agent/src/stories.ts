import type { DocModel, DocNode, HeaderSection } from "@extend-ai/react-docx-doc-model";
import { replaceTableCellParagraph } from "@extend-ai/react-docx-editor-ops";
import {
  findDocxBlock,
  indexDocxBlocks,
  isStaleDocxBlockId,
  localStoryBlockId,
  shortDocxBlockId,
  storyBlockId,
  storyOfBlock,
  type DocxStory,
  type DocxStorySource,
} from "./blocks";
import { invalid, OpFailure, type DocxApplyOpsOptions, type Step } from "./op-core";
import { editTextBox } from "./story-textbox";
import { paragraphText } from "./text";
import type { DocxOp } from "./types";

export { localStoryBlockId, storyBlockId, type DocxStory };

const scope = new WeakMap<DocModel, { story: DocxStory; document: DocModel }>();

export function editingStory(model: DocModel): DocxStory | undefined {
  return scope.get(model)?.story;
}

export function editingDocument(model: DocModel): DocModel {
  return scope.get(model)?.document ?? model;
}

function nodesText(nodes: DocNode[]): string {
  return nodes.map(node => node.type === "paragraph" ? paragraphText(node)
    : node.rows.map(row => row.cells.map(cell => nodesText(cell.nodes)).join("\t")).join("\n")
  ).join("\n");
}

/** Update all references to a shared part without shifting the body or its section boundaries. */
export function updateStory(model: DocModel, source: DocxStorySource, nodes: DocNode[]): DocModel {
  const { metadata } = model;
  const { story, noteId } = source.location;
  if (story === "header" || story === "footer") {
    const property = story === "header" ? "headerSections" : "footerSections";
    const update = (parts: HeaderSection[]) =>
      parts.map(part => part.partName === source.key ? { ...part, nodes } : part);
    const sections = metadata.sections?.map(section =>
      section[property].some(part => part.partName === source.key)
        ? { ...section, [property]: update(section[property]) }
        : section
    );
    return { ...model, metadata: { ...metadata, sections, [property]: update(metadata[property]) } };
  }
  if (story === "footnote" || story === "endnote") {
    const property = story === "footnote" ? "footnotes" : "endnotes";
    const notes = metadata[property]?.map(note => note.id === noteId
      ? { ...note, nodes, text: nodesText(nodes), edited: true } : note);
    return { ...model, metadata: { ...metadata, [property]: notes } };
  }

  const { paragraph, childIndex, parent } = source.textBox!;
  const container = parent ? { ...model, nodes: parent.nodes } : model;
  const target = indexDocxBlocks(container).entries.find(item => item.node === paragraph);
  if (!target) throw new OpFailure("block_not_found", "The text box is no longer in its original paragraph.");
  const updated = editTextBox(model, paragraph, childIndex, nodes);
  let next: DocNode[];
  if (target.cellPath) {
    const { rowIndex, cellIndex } = target.cellPath;
    next = replaceTableCellParagraph(container, target.bodyIndex, rowIndex, cellIndex, paragraph, updated, {
      matchByPosition: true,
      onDiscardSource() {
        throw new OpFailure("unsupported_target", "Cannot safely preserve this text box's surrounding table.");
      },
    }).nodes;
  } else {
    next = container.nodes.slice();
    next[target.bodyIndex] = updated;
  }
  return parent ? updateStory(model, parent, next) : { ...model, nodes: next };
}

const bodyOnly = new Set([
  "setHeaderFooter", "setPageSetup", "insertNote", "deleteNote", "addComment",
]);
const mediaEdits = new Set([
  "insertImage", "replaceImage", "moveImage", "resizeImage", "formatImage", "insertDrawing", "replaceDrawing",
]);

/** Route only explicit story addresses. Untargeted insertions still append to the body. */
export function runStoryOp(
  model: DocModel,
  op: DocxOp,
  _options: DocxApplyOpsOptions,
  runBody: (model: DocModel, op: DocxOp) => Step
): Step | undefined {
  const target = "block" in op ? op.block : "after" in op || "before" in op ? op.after ?? op.before : undefined;
  const story = target && storyOfBlock(target);
  if (!story) return;
  const index = indexDocxBlocks(model, story);
  const resolve = (id: string) => {
    const entry = findDocxBlock(index, id);
    if (!entry?.story || !entry.node.blockId) {
      const detail = isStaleDocxBlockId(index, id)
        ? "This id belongs to an earlier copy of the document."
        : "The requested block does not exist in this story.";
      throw new OpFailure("block_not_found", detail, { block: id });
    }
    return { id: entry.id, source: entry.story, local: entry.node.blockId };
  };
  const entry = resolve(target);
  const source = entry.source;
  const unsupported = (message: string) => new OpFailure("unsupported_target", message, { block: entry.id });
  if (bodyOnly.has(op.op) ||
      ((op.op === "insertBreak" || op.op === "removeBreak") && op.pageSetup.breakType !== "line")) {
    throw unsupported("This operation requires a document body block.");
  }
  if ((story === "footnote" || story === "endnote" || story === "textBox") &&
      (mediaEdits.has(op.op) || (op.op === "formatText" && op.style.link))) {
    throw unsupported("This story cannot create new media or link relationships.");
  }
  const qualify = (id: string) => storyBlockId(story, source.key, id);
  const local = { ...op };
  for (const field of ["block", "after", "before", "next"] as const) {
    if (!(field in op)) continue;
    const ref = (op as Partial<Record<typeof field, string>>)[field];
    if (!ref) continue;
    const other = ref === target ? entry : resolve(ref);
    if (other.source !== source) throw unsupported("All blocks in this operation must belong to the same story.");
    Object.assign(local, { [field]: other.local });
  }
  if ("ids" in local && local.ids) {
    local.ids = local.ids.map(id => {
      const raw = localStoryBlockId(story, source.key, id);
      if (!raw && storyOfBlock(id)) throw invalid("A new block id belongs to another story.");
      if (index.storyAliases?.has(qualify(raw ?? id))) throw invalid("The id already names a block.");
      return raw ?? id;
    });
  }
  const shadow = {
    ...model, nodes: source.nodes,
    metadata: { ...model.metadata, sections: undefined, sectionPropertiesXml: undefined },
  };
  scope.set(shadow, { story, document: model });
  let step: Step;
  try {
    step = runBody(shadow, local);
  } catch (error) {
    if (!(error instanceof OpFailure)) throw error;
    const raw = error.detail.block;
    const block = raw ? qualify(raw) : entry.id;
    const message = raw?.startsWith("docx:")
      ? error.message.replaceAll(raw, () => shortDocxBlockId(index, block)) : error.message;
    throw new OpFailure(error.code, message, { ...error.detail, block });
  }
  if (step.model === shadow) return { model, result: step.result };
  if (!step.model.nodes.length) throw unsupported("Keep at least one block in the story or remove the entire story.");
  const metadata = step.model.metadata === shadow.metadata ? model.metadata : {
    ...step.model.metadata, sections: model.metadata.sections, sectionPropertiesXml: model.metadata.sectionPropertiesXml,
  };
  const { changed, created, removed } = step.result;
  return {
    model: updateStory({ ...model, metadata }, source, step.model.nodes),
    result: {
      ...step.result, changed: changed.map(qualify), created: created.map(qualify), removed: removed.map(qualify),
    },
    rewritten: step.rewritten?.map(qualify),
  };
}
