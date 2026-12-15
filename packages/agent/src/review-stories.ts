import {
  extractDocumentReviewSync,
  setXmlAttribute,
  xmlAttribute,
  type DocModel, type DocNode, type DocumentRevision, type DocxSourceRef,
} from "@extend-ai/react-docx-doc-model";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import { indexDocxBlocks, storyBlockId, type DocxBlockIndex, type DocxStorySource } from "./blocks";
import { OpFailure, unchanged, type DocxApplyOpsOptions, type Step } from "./op-core";
import { inside, xmlTree } from "./revision-xml";
import type { Decision } from "./review-ops";
import { updateStory } from "./stories";

type DecideBody = (model: DocModel, review: Decision, options: DocxApplyOpsOptions) => Step;

function unsupported(): never {
  throw new OpFailure("unsupported_target", "Cannot identify the tracked change safely. Read revisions again.");
}

export function partForStory(model: DocModel, source: DocxStorySource): string {
  const names = model.metadata.sourcePartNames;
  const document = names?.document ?? "word/document.xml";
  while (source.textBox?.parent) source = source.textBox.parent;
  const kind = source.location.story;
  if (kind === "textBox") return document;
  if (kind === "header" || kind === "footer")
    return model.metadata.headerFooterEdits?.find(e => e.partName === source.key)?.copyFrom ?? source.key;
  const key = kind + "s";
  return names?.[key] ?? document.slice(0, document.lastIndexOf("/") + 1) + key + ".xml";
}

export function storyModel(model: DocModel, nodes: DocNode[]): DocModel {
  return {
    nodes,
    metadata: {
      ...model.metadata, sections: undefined, sectionPropertiesXml: undefined,
      headerSections: [], footerSections: [], footnotes: [], endnotes: [], comments: [],
    },
  };
}

function relationshipName(part: string) {
  const at = part.lastIndexOf("/") + 1;
  return part.slice(0, at) + "_rels/" + part.slice(at) + ".rels";
}

/** During a temporary body parse, resolve media and hyperlinks relative to their owning part. */
export function packageForStory(base: OoxmlPackage | undefined, document: string, part: string) {
  if (!base || part === document) return base;
  const local = base.parts.get(relationshipName(part));
  if (!local) return base;
  const name = relationshipName(document);
  const original = base.parts.get(name);
  const rels = xmlTree(local.content);
  const ids = new Set<string>();
  const links = rels.children(rels.root).map(el => {
    const id = xmlAttribute(el.openTag, "Id");
    if (id) ids.add(id);
    const target = xmlAttribute(el.openTag, "Target");
    if (!target || target.startsWith("/") || xmlAttribute(el.openTag, "TargetMode") === "External")
      return rels.raw(el);
    const segments = part.split("/").slice(0, -1);
    for (const segment of target.split("/")) {
      if (segment === "..") segments.pop();
      else if (segment && segment !== ".") segments.push(segment);
    }
    return setXmlAttribute(el.openTag, "Target", "/" + segments.join("/")) + rels.raw(el).slice(el.openTag.length);
  });
  if (original) {
    const common = xmlTree(original.content);
    for (const el of common.children(common.root)) {
      if (!/\/(?:styles|numbering|theme|settings|fontTable)$/.test(xmlAttribute(el.openTag, "Type") ?? "")) continue;
      let id = xmlAttribute(el.openTag, "Id") ?? "rel";
      while (ids.has(id)) id += "_";
      ids.add(id);
      links.push(setXmlAttribute(el.openTag, "Id", id) + common.raw(el).slice(el.openTag.length));
    }
  }
  const content = inside(rels.root, links.join(""));
  return { ...base, parts: new Map(base.parts).set(name, { name, content }) };
}

/** Native references use local block ids. Only block addresses on the agent interface are qualified. */
function storyLookup(model: DocModel, index: DocxBlockIndex = indexDocxBlocks(model, "all")) {
  const byNode = new Map<string, DocxStorySource | null>();
  const key = (kind: string, part: string, node: string) =>
    JSON.stringify([kind.toLowerCase(), kind === "header" || kind === "footer" ? part : "", node]);
  for (const { story, node } of index.entries) {
    if (!story || !node.blockId) continue;
    const id = key(story.location.story, story.key, node.blockId);
    const previous = byNode.get(id);
    byNode.set(id, previous === undefined || previous === story ? story : null);
  }
  return (ref: DocxSourceRef) => {
    // Hidden table members can be addressed through their containing block.
    let node = ref.nodeId;
    while (node) {
      const found = byNode.get(key(ref.story, ref.partName, node));
      if (found !== undefined) return found ?? undefined;
      const at = node.lastIndexOf("/");
      if (at < 0) break;
      node = node.slice(0, at);
    }
  };
}

export function documentRevisions(model: DocModel, index?: DocxBlockIndex): DocumentRevision[] {
  const { revisions } = extractDocumentReviewSync(model);
  let lookup: ReturnType<typeof storyLookup> | undefined;
  return revisions.map(revision => ({
    ...revision,
    sourceRefs: revision.sourceRefs.map(ref => {
      if (ref.story === "body") return ref;
      const story = (lookup ??= storyLookup(model, index))(ref);
      return story ? { ...ref, nodeId: storyBlockId(story.location.story, story.key, ref.nodeId) } : ref;
    }),
  }));
}

export function decideStories(model: DocModel, review: Decision, options: DocxApplyOpsOptions, decideBody: DecideBody): Step {
  const { revisions } = extractDocumentReviewSync(model);
  const single = "revisionId" in review;
  const selected = single ? revisions.filter(r => r.id === review.revisionId) : revisions;
  if (single && selected.length !== 1) unsupported();
  let lookup: ReturnType<typeof storyLookup> | undefined;
  const stories = new Map<DocxStorySource, DocxSourceRef>();
  let body = false;
  for (const revision of selected) {
    const ref = revision.sourceRefs[0];
    if (!ref || ref.story === "body") {
      body = true;
      continue;
    }
    const story = (lookup ??= storyLookup(model))(ref);
    if (!story) unsupported();
    stories.set(story, ref);
  }
  if (!stories.size) return decideBody(model, review, options);
  const output = unchanged("review", model);
  // Resolve nested changes before their containers. Rebuild addresses after a drawing changes its parent.
  const depth = (story: DocxStorySource): number => story.textBox ?
    1 + (story.textBox.parent ? depth(story.textBox.parent) : 0) : 0;
  let refresh = false;
  for (const [initial, ref] of [...stories].sort(([a], [b]) => depth(b) - depth(a))) {
    if (refresh) lookup = storyLookup(output.model);
    const source = lookup?.(ref) ?? unsupported();
    if (source.key !== initial.key) unsupported();
    const local = storyModel(model, source.nodes);
    const qualify = (id: string) => storyBlockId(source.location.story, source.key, id);
    let step: Step;
    try {
      const document = model.metadata.sourcePartNames?.document ?? "word/document.xml";
      const basePackage = packageForStory(options.basePackage, document, partForStory(model, source));
      step = decideBody(local, review, { ...options, basePackage });
    } catch (error) {
      if (!(error instanceof OpFailure) || !error.detail.block) throw error;
      throw new OpFailure(error.code, error.message, { ...error.detail, block: qualify(error.detail.block) });
    }
    if (!step.model.nodes.length) {
      throw new OpFailure("unsupported_target", "A review decision must leave at least one block in each story.");
    }
    output.model = updateStory(output.model, source, step.model.nodes);
    for (const field of ["changed", "created", "removed"] as const)
      output.result[field].push(...step.result[field].map(qualify));
    refresh = !!source.textBox;
  }
  if (body) {
    const step = decideBody(output.model, review, options);
    output.model = step.model;
    output.bodyEdits = step.bodyEdits;
    for (const field of ["changed", "created", "removed"] as const)
      output.result[field].push(...step.result[field]);
  }
  const remaining = extractDocumentReviewSync(output.model).revisions;
  if (single ? remaining.some(r => r.id === review.revisionId) : remaining.length) unsupported();
  return output;
}
