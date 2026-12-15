import {
  allocateBlockId,
  directChildElements,
  escapeXmlText,
  scanBalancedXml,
  xmlAttribute,
  type DocModel,
  type DocNode,
  type DocumentSection,
  type HeaderSection,
  type ParagraphAlignment,
  type ParagraphNode,
  type TextRunNode,
} from "@extend-ai/react-docx-doc-model";
import { findDocxBlock, indexDocxBlocks, localStoryBlockId, storyBlockId } from "./blocks";
import { getSections, withSections } from "./layout-ops";
import { invalid, OpFailure, type DocxApplyOpsOptions, type OpDefinition, type Step } from "./op-core";
import {
  describeProtectedKinds,
  protectedKindsInParagraph,
  protectedKindsInTableFrame,
  withoutAllowed,
} from "./protect";
import type { DocxProtectedKind } from "./types";

const actions = ["set", "append", "remove", "link", "unlink", "configure"] as const;
const variants = ["default", "first", "even"] as const;
const alignments = ["left", "center", "right", "justify"] as const;

export type Op = {
  op: "setHeaderFooter";
  /** A body block in the target section. Defaults to the first section. */
  block?: string;
  headerFooter: {
    type: "header" | "footer";
    variant?: typeof variants[number];
    action?: typeof actions[number];
    align?: ParagraphAlignment;
    differentFirstPage?: boolean;
    evenAndOddHeaders?: boolean;
  };
  /** {PAGE} and {NUMPAGES} insert live page number and page count fields. */
  text?: string;
  ids?: string[];
};

type Config = Op["headerFooter"];
type PartEdit = NonNullable<DocModel["metadata"]["headerFooterEdits"]>[number];

const properties = {
  type: { type: "string", enum: ["header", "footer"] },
  variant: { type: "string", enum: [...variants] },
  action: { type: "string", enum: [...actions] },
  align: { type: "string", enum: [...alignments] },
  differentFirstPage: { type: "boolean", description: "Applies to this section." },
  evenAndOddHeaders: { type: "boolean", description: "Applies to the entire document." },
};

export const definitions: Record<Op["op"], OpDefinition> = {
  setHeaderFooter: {
    fields: ["block", "headerFooter", "text"],
    label: "Edit header or footer",
    help: "Target the section containing a body block (default first section). headerFooter.type is header or footer. Set replaces the whole variant with text, append adds a paragraph, remove clears it, link inherits from the previous section, unlink copies the inherited story, configure changes page options only. Use {PAGE} and {NUMPAGES} in text for live fields. Setting first or even enables the corresponding page option by default.",
    properties: {
      headerFooter: { type: "object", properties, required: ["type"], additionalProperties: false },
    },
  },
};

export function parse(value: Record<string, unknown>): Op {
  const input = value.headerFooter;
  if (!input || typeof input !== "object" || Array.isArray(input) ||
      Object.keys(input).some(key => !Object.hasOwn(properties, key))) {
    throw invalid("Supply a headerFooter object with supported settings.");
  }
  const config = Object.fromEntries(Object.entries(input).filter(([, v]) => v != null)) as Config;
  const { type, action = "set", variant = "default", align, differentFirstPage, evenAndOddHeaders } = config;
  if ((type !== "header" && type !== "footer") || !variants.includes(variant) ||
      !actions.includes(action) || (align !== undefined && !alignments.includes(align)) ||
      [differentFirstPage, evenAndOddHeaders].some(v => v !== undefined && typeof v !== "boolean")) {
    throw invalid("Invalid header or footer settings.");
  }
  const { block, text, ids } = value;
  if (block != null && (typeof block !== "string" || !block)) {
    throw invalid("Select the section by a body block id.");
  }
  if (action === "set" || action === "append") {
    if (typeof text !== "string" || /[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u.test(text)) {
      throw invalid("Supply header or footer text without control characters.");
    }
  } else if (text != null || align !== undefined) {
    throw invalid("Only set and append accept text or alignment.");
  }
  if (action === "configure" && differentFirstPage === undefined && evenAndOddHeaders === undefined) {
    throw invalid("Choose differentFirstPage or evenAndOddHeaders to configure.");
  }
  if (ids != null && (!Array.isArray(ids) || ids.some(id => !id || typeof id !== "string"))) {
    throw invalid("Invalid header or footer block ids.");
  }
  return {
    op: "setHeaderFooter", headerFooter: config,
    ...(block ? { block } : {}),
    ...(typeof text === "string" ? { text: text.replace(/\r\n?/g, "\n") } : {}),
    ...(ids ? { ids } : {}),
  };
}

function textRuns(text: string): TextRunNode[] {
  const runs: TextRunNode[] = [];
  let cursor = 0;
  for (const match of text.matchAll(/\{(PAGE|NUMPAGES)\}/g)) {
    if (cursor < match.index!) runs.push({ type: "text", text: text.slice(cursor, match.index) });
    runs.push({ type: "text", text: "", fieldInstruction: match[1] });
    cursor = match.index! + match[0].length;
  }
  if (cursor < text.length || !runs.length) runs.push({ type: "text", text: text.slice(cursor) });
  return runs;
}

const pageField = /^\s*(?:PAGE|NUMPAGES)(?:\s|$)/i;

function hasOnlyPageFields(xml: string): boolean {
  const scan = scanBalancedXml(xml);
  const instructions = scan.elements.filter(el => el.tagName === "w:fldSimple" || el.tagName === "w:instrText");
  return !scan.malformed && instructions.length > 0 && instructions.every(el => pageField.test(
    el.tagName === "w:fldSimple" ? xmlAttribute(el.openTag, "w:instr") ?? "" : xml.slice(el.openEnd, el.closeStart)
  ));
}

function checkReplacement(nodes: DocNode[], options: DocxApplyOpsOptions) {
  const kinds: DocxProtectedKind[] = [];
  function visit(node: DocNode) {
    if (node.type === "table") {
      kinds.push(...protectedKindsInTableFrame(node));
      if (node.reviewRows?.length) kinds.push("trackedChange");
      for (const row of node.rows) for (const cell of row.cells) cell.nodes.forEach(visit);
    } else {
      for (const kind of protectedKindsInParagraph(node)) {
        if (kind !== "field" || !hasOnlyPageFields(node.sourceXml ?? "")) kinds.push(kind);
      }
      for (const child of node.children) {
        if (child.type === "image") kinds.push("drawing");
        else if (child.type === "form-field" || child.noteReference ||
            (child.fieldInstruction && !pageField.test(child.fieldInstruction))) kinds.push("field");
      }
    }
  }
  nodes.forEach(visit);
  const blocked = withoutAllowed(kinds, options.allowLoss);
  if (blocked.length) {
    throw new OpFailure("protected_content",
      "Replacing this story would remove " + describeProtectedKinds(blocked) + ". Edit a paragraph or append instead.",
      { protected: blocked });
  }
}

function xmlValue(value: string): string {
  return escapeXmlText(value).replaceAll('"', "&quot;");
}

export function sectionMarkup(section: DocumentSection, type: Config["type"], variant: string) {
  const xml = section.sectionPropertiesXml ?? "<w:sectPr/>";
  const scan = scanBalancedXml(xml);
  const root = scan.elements[0];
  if (scan.malformed || root?.tagName !== "w:sectPr") {
    throw new OpFailure("unsupported_target", "Cannot edit malformed section properties.");
  }
  const children = directChildElements(scan, root);
  const tag = "w:" + type + "Reference";
  const references = children.filter(el => el.tagName === tag &&
    (xmlAttribute(el.openTag, "w:type") ?? "default") === variant);
  if (references.length > 1) throw new OpFailure("unsupported_target", "Ambiguous header or footer references.");
  const old = references[0];
  return {
    id: old && xmlAttribute(old.openTag, "r:id"),
    update(reference: string | null | undefined, first: boolean | undefined) {
      const changes: { start: number; end: number; text: string }[] = [];
      if (first !== undefined) {
        const current = children.find(el => el.tagName === "w:titlePg");
        const next = children.find(el => /^w:(textDirection|bidi|rtlGutter|docGrid|printerSettings|sectPrChange)$/.test(el.tagName));
        const start = current?.start ?? next?.start ?? root.closeStart;
        changes.push({ start, end: current?.end ?? start, text: first ? "<w:titlePg/>" : "" });
      }
      if (reference !== undefined) {
        // Some readers lose the first-page footer if it precedes the header references.
        const next = children.find(el => el.tagName !== "w:headerReference" &&
          (type === "header" || el.tagName !== "w:footerReference"));
        const start = old?.start ?? next?.start ?? root.closeStart;
        changes.push({ start, end: old?.end ?? start,
          text: reference ? `<${tag} w:type="${xmlValue(variant)}" r:id="${xmlValue(reference)}"/>` : "" });
      }
      if (!changes.length) return section.sectionPropertiesXml;
      let result = xml;
      for (const { start, end, text } of changes.sort((a, b) => b.start - a.start || b.end - a.end)) {
        result = result.slice(0, start) + text + result.slice(end);
      }
      return root.selfClosing
        ? root.openTag.replace(/\/>$/, ">") + result.slice(root.openEnd) + "</w:sectPr>"
        : result;
    },
  };
}

function newPart(
  model: DocModel,
  sections: DocumentSection[],
  type: Config["type"],
  source: HeaderSection | undefined,
  base: DocxApplyOpsOptions["basePackage"]
): PartEdit {
  const pending = model.metadata.headerFooterEdits ?? [];
  const copyFrom = source && (pending.find(edit => edit.partName === source.partName)?.copyFrom ?? source.partName);
  const document = model.metadata.sourcePartNames?.document ?? "word/document.xml";
  const owner = copyFrom ?? document;
  const dir = owner.slice(0, owner.lastIndexOf("/") + 1);
  if (!/^[\w./%-]*$/.test(dir) || dir.includes("..") || dir.startsWith("/")) {
    throw new OpFailure("unsupported_target", "Cannot safely allocate a header or footer in this package.");
  }
  const used = new Set([
    ...sections.flatMap(s => [...s.headerSections, ...s.footerSections].map(h => h.partName)),
    ...pending.map(edit => edit.partName),
  ]);
  const ids = new Set(pending.map(edit => edit.relationshipId));
  if (base) {
    const at = document.lastIndexOf("/") + 1;
    const name = document.slice(0, at) + "_rels/" + document.slice(at) + ".rels";
    for (const element of scanBalancedXml(base.parts.get(name)?.content ?? "").elements) {
      const id = xmlAttribute(element.openTag, "Id");
      if (id) ids.add(id);
    }
  }
  for (const section of sections) {
    for (const element of scanBalancedXml(section.sectionPropertiesXml ?? "").elements) {
      const id = xmlAttribute(element.openTag, "r:id");
      if (id) ids.add(id);
    }
  }
  for (let n = 1; ; n++) {
    const filename = type + "Docx" + n + ".xml";
    const partName = dir + filename;
    const relationshipId = "rIdDocx" + type + n;
    if (!used.has(partName) && !ids.has(relationshipId) && !base?.parts.has(partName) &&
        !base?.binaryAssets.has(partName) && !base?.parts.has(dir + "_rels/" + filename + ".rels")) {
      return { type, partName, relationshipId, copyFrom };
    }
  }
}

export function apply(model: DocModel, op: Op, options: DocxApplyOpsOptions): Step {
  const { type, action = "set", variant = "default", align } = op.headerFooter;
  const sections = getSections(model).slice();
  const key = type === "header" ? "headerSections" : "footerSections";
  let at = 0;
  if (op.block) {
    const entry = findDocxBlock(indexDocxBlocks(model), op.block);
    if (!entry || entry.story) {
      throw new OpFailure("block_not_found", "Select a body block in the desired section.", { block: op.block });
    }
    while (sections[at + 1]?.startNodeIndex <= entry.bodyIndex) at++;
  }
  if (action === "link" && at === 0) throw invalid("The first section has no previous section.");
  const section = sections[at];
  const matches = (story: HeaderSection) => (story.referenceType ?? "default") === variant;
  const current = section[key].find(matches);
  let previous: HeaderSection | undefined;
  for (let i = at - 1; i >= 0 && !previous; i--) previous = sections[i][key].find(matches);
  const shared = current && sections.some((s, i) =>
    s[key].some(story => story.partName === current.partName && (i !== at || !matches(story)))
  );
  const markup = sectionMarkup(section, type, variant);
  const result: Step["result"] = { op: op.op, created: [], changed: [], removed: [] };
  const edits: PartEdit[] = [];
  const setting = action === "set" || action === "append";
  const first = op.headerFooter.differentFirstPage ?? (setting && variant === "first" ? true : undefined);
  const even = op.headerFooter.evenAndOddHeaders ?? (setting && variant === "even" ? true : undefined);
  let next = current;
  let reference: string | null | undefined;

  if (current && !shared && (action === "set" || action === "remove" || action === "link")) {
    checkReplacement(current.nodes, options);
  }
  if (action === "link" || (action === "remove" && !previous)) {
    next = undefined;
    if (markup.id) reference = null;
  } else if (setting || action === "remove" || (action === "unlink" && (!current || shared))) {
    // A missing reference inherits. Clearing an inherited story requires an explicit empty one.
    const reuse = current && !shared ? current : undefined;
    const source = action === "append" || action === "unlink" ? current ?? previous : undefined;
    let partName = reuse?.partName;
    if (!partName) {
      const edit = newPart(model, sections, type, source, options.basePackage);
      edits.push(edit);
      partName = edit.partName;
      reference = edit.relationshipId;
    }
    const nodes = source?.nodes.slice() ?? [];
    const identifier = (id: string) => storyBlockId(type, partName, id);
    if (!reuse) {
      for (const node of nodes) if (node.blockId) result.created.push(identifier(node.blockId));
    }
    if (setting || !nodes.length) {
      const existing = reuse?.nodes[0];
      const same = action !== "append" && existing?.type === "paragraph" ? existing : undefined;
      let blockId = same?.blockId;
      if (blockId) result.changed.push(identifier(blockId));
      else {
        if (op.ids) {
          blockId = localStoryBlockId(type, partName, op.ids[result.created.length] ?? "");
          if (!blockId || nodes.some(node => node.blockId === blockId)) throw invalid("Invalid story block id.");
        } else {
          do { blockId = allocateBlockId(); } while (nodes.some(node => node.blockId === blockId));
        }
        result.created.push(identifier(blockId));
      }
      const paragraph: ParagraphNode = {
        type: "paragraph", blockId,
        children: textRuns(op.text ?? ""),
        style: align ? { ...same?.style, align } : same?.style,
      };
      nodes.push(paragraph);
    }
    next = { partName, referenceType: variant, nodes };
  }
  if (op.ids && (op.ids.length !== result.created.length || op.ids.some((id, i) => id !== result.created[i]))) {
    throw invalid("Invalid pinned header or footer ids.");
  }
  if (current && !shared && current !== next) {
    const retained = new Set(next?.nodes.map(node => node.blockId));
    for (const node of current.nodes) {
      if (node.blockId && !retained.has(node.blockId)) {
        result.removed.push(storyBlockId(type, current.partName, node.blockId));
      }
    }
  }
  const sectionPropertiesXml = markup.update(reference, first);
  const evenChanged = even !== undefined && even !== model.metadata.compatibility?.evenAndOddHeaders;
  if (sectionPropertiesXml === section.sectionPropertiesXml && next === current && !evenChanged) {
    return { model, result };
  }
  const stories = section[key].slice();
  if (current) stories.splice(stories.indexOf(current), 1, ...(next ? [next] : []));
  else if (next) stories.push(next);
  sections[at] = { ...section, sectionPropertiesXml, [key]: stories };
  if (current && current.partName !== next?.partName && markup.id) {
    const stillUsed = sections.some(s => scanBalancedXml(s.sectionPropertiesXml ?? "").elements.some(
      el => xmlAttribute(el.openTag, "r:id") === markup.id
    ));
    if (!stillUsed) edits.push({ type, partName: current.partName, relationshipId: markup.id, remove: true });
  }
  const edited = withSections(model, sections);
  if (edits.length) {
    edited.metadata.headerFooterEdits = [...(model.metadata.headerFooterEdits ?? []), ...edits];
  }
  if (evenChanged) {
    edited.metadata.compatibility = { ...model.metadata.compatibility, evenAndOddHeaders: even };
  }
  const anchors = evenChanged ? sections : sectionPropertiesXml !== section.sectionPropertiesXml ? [section] : [];
  const changed = new Set(result.changed);
  for (const anchor of anchors) {
    const id = model.nodes[anchor.startNodeIndex]?.blockId;
    if (id) changed.add(id);
  }
  if (sectionPropertiesXml !== section.sectionPropertiesXml && sections[at + 1]) {
    const id = model.nodes[sections[at + 1].startNodeIndex - 1]?.blockId;
    if (id) changed.add(id);
  }
  result.changed = [...changed];
  return { model: edited, result };
}
