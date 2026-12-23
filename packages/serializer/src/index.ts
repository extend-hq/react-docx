import { hasCommentEdits, withCommentEdits } from "./comment-edits";
import { withDrawingParts } from "./drawing-parts";
import { prepare as withHeaderParts, preserveStoryNamespaces } from "./header-parts";
import { prepareImageEdits } from "./image-edits";
import { noteOrder, withNoteParts } from "./note-parts";
import { withHeadingStyles } from "./heading-styles";
import { withLists } from "./numbering";
import { bodyRanges } from "./body-ranges";
import { restoreExternalImages, withRevisionLinks, retainSourceDrawingXml, type DocModel, type ImageRunNode } from "@extend-ai/react-docx-doc-model";
import { packageToArrayBuffer, parseDocx, type OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import { initWasm, wasmCanPreserveImagePaintSource, mapsToWasmPackage, wasmModelToDocumentXml, wasmSerializeDocx } from "@extend-ai/react-docx-wasm";
import { prepareModelForSerialization } from "./prepare-model";
export { prepareModelForSerialization, withDrawingParts };
export { drawingChartData, type DrawingChart } from "./drawing-parts";

function prepareExport(model: DocModel, base?: OoxmlPackage) {
  const linked = withRevisionLinks(base, model.metadata.sourcePartNames?.document, model.metadata.revisionLinks);
  const headers = withHeaderParts(model, withLists(model, withHeadingStyles(model, linked)));
  const pkg = withDrawingParts(model, headers);
  const images = prepareImageEdits(retainSourceDrawingXml(model, pkg));
  return { pkg, images, notes: noteOrder(model), snapshot: prepareModelForSerialization(images.model) };
}

export async function modelToDocumentXml(
  model: DocModel,
  basePackage?: OoxmlPackage
): Promise<string> {
  await initWasm();
  model = restoreExternalImages(model);
  const { pkg, snapshot, images, notes } = prepareExport(model, basePackage);
  const xml = await wasmModelToDocumentXml(snapshot, pkg ? mapsToWasmPackage(pkg) : undefined);
  return notes.restore(images.restore(bodyRanges(model, pkg)?.restore(xml) ?? xml));
}

export async function serializeDocModel(
  model: DocModel,
  basePackage?: OoxmlPackage
): Promise<OoxmlPackage> {
  await initWasm();
  const bytes = await serializeDocx(model, basePackage);
  return parseDocx(bytes);
}

export async function serializeDocx(
  model: DocModel,
  basePackage?: OoxmlPackage
): Promise<ArrayBuffer> {
  await initWasm();
  model = restoreExternalImages(model);
  const { pkg, snapshot, images, notes } = prepareExport(model, basePackage);
  const source = preserveStoryNamespaces(snapshot, await withNoteParts(snapshot, pkg));
  const bytes = await wasmSerializeDocx(snapshot, source ? mapsToWasmPackage(source) : undefined);
  const ranges = bodyRanges(model, source);
  const comments = hasCommentEdits(model);
  if (!ranges && !images.active && !notes.active && !comments) return bytes;
  const result = await parseDocx(bytes);
  let changed = false;
  for (const [name, part] of result.parts) {
    let content = name === ranges?.name ? ranges.restore(part.content) : part.content;
    if (images.active) content = images.restore(content);
    if (notes.active) content = notes.restore(content, name);
    if (content !== part.content) {
      result.parts.set(name, { ...part, content });
      changed = true;
    }
  }
  if (comments) return packageToArrayBuffer(withCommentEdits(model, result, basePackage));
  return changed ? packageToArrayBuffer(result) : bytes;
}

export async function canPreserveImagePaintSource(
  image: ImageRunNode,
  basePackage?: OoxmlPackage,
  ownerPartName?: string
): Promise<boolean> {
  return wasmCanPreserveImagePaintSource(
    restoreExternalImages(image),
    basePackage ? mapsToWasmPackage(basePackage) : undefined,
    ownerPartName
  );
}
