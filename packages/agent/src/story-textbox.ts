import type { DocModel, DocNode, ParagraphNode } from "@extend-ai/react-docx-doc-model";
import { currentParagraphXml, type XmlElementRange } from "@extend-ai/react-docx-editor-ops";
import { prepareModelForSerialization } from "@extend-ai/react-docx-serializer";
import { wasmModelToDocumentXmlSync } from "@extend-ai/react-docx-wasm";
import { previewDrawing } from "./drawing-preview";
import { OpFailure } from "./op-core";
import { inside, xmlTree } from "./revision-xml";
import { paragraphText } from "./text";

function unsupported(): never {
  throw new OpFailure("unsupported_target", "This text box cannot be edited without changing its drawing or losing related content.");
}

function serializeContent(model: DocModel, nodes: DocNode[]): string[] {
  const document = prepareModelForSerialization({
    nodes,
    metadata: {
      sourceParts: 0, warnings: [], headerSections: [], footerSections: [],
      paragraphStyles: model.metadata.paragraphStyles,
      defaultParagraphStyleId: model.metadata.defaultParagraphStyleId,
      numberingDefinitions: model.metadata.numberingDefinitions,
    },
  });
  const tree = xmlTree(wasmModelToDocumentXmlSync(document));
  const body = tree.children(tree.root).find(el => el.tagName === "w:body");
  if (!body) unsupported();
  const content = tree.children(body).filter(el => el.tagName !== "w:sectPr");
  if (content.length !== nodes.length) unsupported();
  return content.map(tree.raw);
}

function patch(source: string, changes: { element: XmlElementRange; value: string }[], origin = 0): string {
  let result = source;
  for (const { element, value } of changes.sort((a, b) => b.element.start - a.element.start)) {
    result = result.slice(0, element.start - origin) + value + result.slice(element.end - origin);
  }
  return result;
}

/** Preserve the drawing envelope, including any matching alternate rendering. */
export function editTextBox(
  model: DocModel,
  paragraph: ParagraphNode,
  childIndex: number,
  contentNodes: DocNode[]
): ParagraphNode {
  const image = paragraph.children[childIndex];
  const xml = currentParagraphXml(paragraph);
  if (image?.type !== "image" || !image.contentNodes || !image.sourceXml || !xml || !contentNodes.length)
    unsupported();
  if (image.contentNodes === contentNodes) return paragraph;
  try {
    const source = image.sourceXml;
    const tree = xmlTree(xml);
    const occurrences = tree.elements.filter(el => el.end - el.start === source.length && tree.raw(el) === source);
    const copies = paragraph.children.flatMap((child, i) =>
      child.type === "image" && child.sourceXml === source ? [i] : []);
    const target = occurrences[copies.indexOf(childIndex)];
    if (!target || occurrences.length !== copies.length) unsupported();
    const envelope = tree.elements.find(el => el.tagName === "mc:AlternateContent" &&
      el.start < target.start && target.end < el.end);
    const boxes = tree.elements.filter(el => el.tagName === "w:txbxContent" &&
      el.start >= (envelope ?? target).start && el.end <= (envelope ?? target).end);
    const active = boxes.filter(el => el.start >= target.start && el.end <= target.end);
    if (!active.length) unsupported();
    if (envelope && tree.children(envelope).some(branch =>
      boxes.filter(el => el.start > branch.start && el.end < branch.end).length !== 1)) unsupported();
    if (boxes.some(el => !active.includes(el) && tree.inner(el) !== tree.inner(active[0]!))) unsupported();
    // Grouped shapes share a flat list of blocks. Do not move a block across
    // a shape boundary when the grouping cannot be inferred after an edit.
    const previous = image.contentNodes;
    if (active.length > 1 && (previous.length !== contentNodes.length ||
        previous.some((node, i) => node.blockId !== contentNodes[i]?.blockId))) unsupported();
    const blocks = serializeContent(model, contentNodes);
    if (/<[^>]*\s(?:r|o):(?:embed|link|id|relid)\s*=/.test(source + blocks.join(""))) unsupported();
    let offset = 0;
    const edits = active.map(element => {
      const original = tree.children(element);
      if (original.some(el => el.tagName !== "w:p" && el.tagName !== "w:tbl")) unsupported();
      const content = active.length === 1 ? blocks : blocks.slice(offset, offset + original.length);
      offset += original.length;
      return { element, value: inside(element, content.join("")) };
    });
    if (offset !== previous.length) unsupported();
    const updated = patch(source, edits, target.start);
    // Bare VML boxes without visible text produce no preview. Give the renderer
    // a blank run only in its temporary input, keeping the native story empty.
    const blankVml = target.tagName === "w:pict" && active.length === 1 &&
      !source.includes("<v:group") && contentNodes.every(node => node.type === "paragraph" &&
        node.children.every(child => child.type === "text" && !child.text && !child.noteReference));
    const render = blankVml ? patch(source, [{
      element: active[0]!,
      value: inside(active[0]!, '<w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p>'),
    }], target.start) : updated;
    const preview = previewDrawing(target.tagName === "w:r" ? render : `<w:r>${render}</w:r>`);
    if (!blankVml && (preview.contentNodes?.length !== contentNodes.length || contentNodes.some((node, i) => {
      const parsed = preview.contentNodes?.[i];
      return node.type !== parsed?.type || (node.type === "paragraph" && parsed.type === "paragraph" &&
        paragraphText(parsed) !== paragraphText(node));
    }))) unsupported();
    const children = paragraph.children.slice();
    children[childIndex] = {
      ...image,
      src: preview.src,
      contentType: preview.contentType,
      data: preview.data,
      paintBounds: undefined,
      textBoxText: undefined,
      sourceXml: updated,
      contentNodes,
    };
    for (const element of boxes) {
      if (!active.includes(element)) edits.push({ element, value: inside(element, blocks.join("")) });
    }
    return { ...paragraph, children, sourceXml: patch(xml, edits), sourceTextPatch: undefined };
  } catch {
    unsupported();
  }
}
