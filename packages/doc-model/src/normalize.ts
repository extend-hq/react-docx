import { wasmReviewReady } from "@extend-ai/react-docx-wasm";
import type {
  DocModel,
  DocNode,
  DocumentNoteDefinition,
  ImageRunNode,
  ParagraphChildNode,
  ParagraphNode,
  TableCellContentNode,
  TextStyle
} from "./types";
import { decodeXmlText } from "./xml";
import { normalizeCellShading } from "./table-shading";
import { readTextDirection } from "./text-direction";
import { invalidateFormFieldSource, resolveFormFieldSourcePreview } from "./form-field";
import { imageDataSource, isOpenDocumentModel } from "./opendocument";
import { extractDocumentReviewSync } from "./review";

interface NormalizeContext {
  invalidated: Set<object>;
  decodeStyleAttributes: boolean;
  /** OpenDocument images have no `src`; it is built from their bytes. */
  fillImageSources: boolean;
}

function normalizeUint8Array(value: unknown): Uint8Array | undefined {
  if (value instanceof Uint8Array) {
    return value;
  }
  if (Array.isArray(value)) {
    return Uint8Array.from(value as number[]);
  }
  return undefined;
}

/** Word ignores EXIF orientation, but browsers apply it to pictures embedded in the generated SVG. */
function ignoreExifOrientation(src: string | undefined): string | undefined {
  return src?.startsWith("data:image/svg+xml;charset=utf-8,")
    ? src.replace(/%3Cimage%20(?!style)/g, "%3Cimage%20style%3D%22image-orientation%3Anone%22%20")
    : src;
}

function normalizeParagraphChild(
  child: ParagraphChildNode,
  context: NormalizeContext
): ParagraphChildNode {
  const { invalidated } = context;
  if (child.type === "form-field" && child.sourcePreview) {
    const image = resolveFormFieldSourcePreview(child);
    if (!image) {
      const stateChanged = typeof child.sourcePreview.checked === "boolean" && (
        child.fieldType !== "checkbox" ||
        child.sourcePreview.checked !== Boolean(child.checked ?? child.widget?.checkbox?.defaultChecked)
      );
      const normalized = stateChanged
        ? invalidateFormFieldSource(child)
        : { ...child, sourcePreview: undefined };
      if (stateChanged) invalidated.add(normalized);
      return normalized;
    }
    const normalizedImage = normalizeParagraphChild(image, context) as ImageRunNode;
    return normalizedImage === image
      ? child
      : { ...child, sourcePreview: { ...child.sourcePreview, image: normalizedImage } };
  }
  if (child.type !== "image") {
    return child;
  }

  const image = child as ImageRunNode;
  const data = normalizeUint8Array(image.data);
  const modelAsset = image.model3d?.asset;
  const modelData = normalizeUint8Array(modelAsset?.data);
  const model3d = modelAsset && modelData !== modelAsset.data
    ? { ...image.model3d!, asset: { ...modelAsset, data: modelData } }
    : image.model3d;
  const src = context.fillImageSources && !image.src && !image.contentNodes
    ? imageDataSource({ data, contentType: image.contentType })
    : ignoreExifOrientation(image.src);
  if (data === image.data && model3d === image.model3d && src === image.src && !image.contentNodes) {
    return child;
  }

  return {
    ...image,
    ...(src === image.src ? {} : { src }),
    data,
    model3d,
    contentNodes: image.contentNodes?.map((node) => normalizeDocNode(node, context))
  };
}

function normalizeTableCellContent(node: TableCellContentNode, context: NormalizeContext): TableCellContentNode {
  return normalizeDocNode(node, context) as TableCellContentNode;
}

function normalizeFontNames(paragraph: ParagraphNode): void {
  const xml = paragraph.sourceXml;
  if (!xml?.includes("&") || !/<w:rFonts\b[^>]*&/.test(xml)) return;
  function normalize<T extends { style?: TextStyle }>(run: T): T {
    if (!run.style) return run;
    let style = run.style;
    for (const key of [
      "fontFamily", "sourceFontFamily",
      "fontFamilyAscii", "fontFamilyHAnsi", "fontFamilyEastAsia", "fontFamilyCs",
      "resolvedFontFamilyAscii", "resolvedFontFamilyHAnsi", "resolvedFontFamilyEastAsia", "resolvedFontFamilyCs",
    ] as const) {
      const value = style[key];
      if (!value?.includes("&") || !xml!.includes(value)) continue;
      const decoded = decodeXmlText(value);
      if (decoded === value) continue;
      if (style === run.style) style = { ...style };
      style[key] = decoded;
    }
    return style === run.style ? run : { ...run, style };
  }
  paragraph.children = paragraph.children.map(child => child.type === "text" ? normalize(child) : child);
  if (paragraph.sourceRunProvenance)
    paragraph.sourceRunProvenance = { runs: paragraph.sourceRunProvenance.runs.map(normalize) };
}

function normalizeTrackedHighlights(paragraph: ParagraphNode): void {
  const xml = paragraph.sourceXml;
  if (!xml?.includes("<w:rPrChange") || !xml.includes("<w:highlight")) return;
  // Prebuilt models can be normalized before the host configures or loads WASM.
  if (!wasmReviewReady()) return;

  // A nested prior color can be picked up as the current color when the new run has none.
  // Use revision ranges so adjacent runs and the original review markup stay intact.
  const { revisions } = extractDocumentReviewSync({
    nodes: [paragraph],
    metadata: { sourceParts: 0, warnings: [], headerSections: [], footerSections: [], paragraphStyles: [] },
  });
  const runs = paragraph.sourceRunProvenance?.runs.slice();
  for (const { kind, scope, properties, childStart, childEnd } of revisions) {
    if (kind !== "formatting" || scope !== "text" || !properties ||
        childStart === undefined || childEnd === undefined) continue;
    const prior = properties.before.find((p) => p.name === "w:highlight")?.attributes?.["w:val"];
    if (!prior || properties.after.some((p) => p.name === "w:highlight")) continue;
    for (let i = childStart; i < childEnd; i++) {
      const child = paragraph.children[i];
      if (child?.type !== "text" || child.style?.highlight !== prior) continue;
      const style = { ...child.style, highlight: undefined };
      paragraph.children[i] = { ...child, style };
      const run = runs?.[i];
      if (runs && run?.style?.highlight === prior) {
        runs[i] = { ...run, style: { ...run.style, highlight: undefined } };
      }
    }
  }
  if (runs) paragraph.sourceRunProvenance = { runs };
}

function normalizeDocNode(node: DocNode, context: NormalizeContext): DocNode {
  const { invalidated } = context;
  if (node.type === "paragraph") {
    const children = node.children.map((child) => normalizeParagraphChild(child, context));
    const stateChanged = invalidated.size > 0 && children.some((child) => invalidated.has(child));
    const normalized = {
      ...node,
      reviewContent: node.reviewContent?.map((fragment) => ({
        ...fragment,
        children: fragment.children.map((child) => normalizeParagraphChild(child, context)),
      })),
      ...(stateChanged ? { sourceXml: undefined, sourceTextPatch: undefined } : {}),
      children
    };
    const style = normalized.style;
    if (context.decodeStyleAttributes && (style?.styleId?.includes("&") || style?.styleName?.includes("&"))) {
      normalized.style = {
        ...style,
        styleId: style.styleId && decodeXmlText(style.styleId),
        styleName: style.styleName && decodeXmlText(style.styleName),
      };
    }
    normalizeFontNames(normalized);
    readTextDirection(normalized);
    normalizeTrackedHighlights(normalized);
    if (stateChanged) invalidated.add(normalized);
    return normalized;
  }

  const rows = node.rows.map((row) => ({
    ...row,
    cells: row.cells.map((cell) => ({
      ...cell,
      nodes: cell.nodes.map((content) => normalizeTableCellContent(content, context))
    }))
  }));
  const stateChanged = invalidated.size > 0 && rows.some((row) => row.cells.some((cell) => cell.nodes.some((content) => invalidated.has(content))));
  const normalized = {
    ...node,
    reviewRows: node.reviewRows?.map((fragment) => ({
      ...fragment,
      row: (normalizeDocNode({ type: "table", rows: [fragment.row] }, context) as typeof node).rows[0],
    })),
    ...(stateChanged ? { sourceXml: undefined, sourceTextPatches: undefined } : {}),
    rows
  };
  normalizeCellShading(normalized);
  if (stateChanged) invalidated.add(normalized);
  return normalized;
}

/** Native numbering follows the first reference to each note, regardless of its identifier. */
export function notesInReferenceOrder(
  nodes: readonly DocNode[],
  kind: "footnote" | "endnote",
  notes: DocumentNoteDefinition[]
): DocumentNoteDefinition[] {
  if (notes.length < 2) return notes;
  const order = new Map<number, number>();
  function visit(node: DocNode) {
    if (node.type === "table") {
      for (const row of node.rows) for (const cell of row.cells) cell.nodes.forEach(visit);
      return;
    }
    for (const child of node.children) {
      if (child.type !== "text" || child.noteReference?.kind !== kind) continue;
      const { id } = child.noteReference;
      if (!order.has(id)) order.set(id, order.size);
    }
  }
  nodes.forEach(visit);
  return [...notes].sort((a, b) => (order.get(a.id) ?? order.size) - (order.get(b.id) ?? order.size));
}

export function normalizeDocModel(model: DocModel): DocModel {
  return normalizeModel(model, false);
}

/** Only the raw Word import still has XML entities in paragraph style attributes. */
export function normalizeImportedDocModel(model: DocModel): DocModel {
  return normalizeModel(model, !isOpenDocumentModel(model));
}

function normalizeModel(model: DocModel, decodeStyleAttributes: boolean): DocModel {
  const context: NormalizeContext = {
    invalidated: new Set<object>(),
    decodeStyleAttributes,
    fillImageSources: isOpenDocumentModel(model),
  };
  const { defaultParagraphStyleId, paragraphStyles } = model.metadata;
  const normalize = (node: DocNode): DocNode => normalizeDocNode(node, context);
  const notes = (kind: "footnote" | "endnote") => {
    const definitions = model.metadata[`${kind}s`];
    return definitions && notesInReferenceOrder(model.nodes, kind, definitions).map((note) => ({
      ...note,
      nodes: note.nodes?.map(normalize)
    }));
  };
  return {
    ...model,
    nodes: model.nodes.map(normalize),
    metadata: {
      ...model.metadata,
      defaultParagraphStyleId: decodeStyleAttributes && defaultParagraphStyleId
        ? decodeXmlText(defaultParagraphStyleId) : defaultParagraphStyleId,
      paragraphStyles: decodeStyleAttributes ? paragraphStyles.map((style) => ({
        ...style,
        id: decodeXmlText(style.id),
        name: decodeXmlText(style.name),
        basedOnId: style.basedOnId && decodeXmlText(style.basedOnId),
        nextStyleId: style.nextStyleId && decodeXmlText(style.nextStyleId),
      })) : paragraphStyles,
      headerSections: model.metadata.headerSections.map((section) => ({
        ...section,
        nodes: section.nodes.map(normalize)
      })),
      footerSections: model.metadata.footerSections.map((section) => ({
        ...section,
        nodes: section.nodes.map(normalize)
      })),
      sections: model.metadata.sections?.map((section) => ({
        ...section,
        headerSections: section.headerSections.map((header) => ({
          ...header,
          nodes: header.nodes.map(normalize)
        })),
        footerSections: section.footerSections.map((footer) => ({
          ...footer,
          nodes: footer.nodes.map(normalize)
        }))
      })),
      footnotes: notes("footnote"),
      comments: model.metadata.comments?.map((comment) => ({
        ...comment,
        nodes: comment.nodes?.map(normalize)
      })),
      endnotes: notes("endnote")
    }
  };
}
