import { withLists } from "./numbering";
import { bodyRanges } from "./body-ranges";
import { withRevisionLinks, retainSourceDrawingXml, type DocModel, type ImageRunNode } from "@extend-ai/react-docx-doc-model";
import { packageToArrayBuffer, parseDocx, type OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import { initWasm, wasmCanPreserveImagePaintSource, mapsToWasmPackage, wasmModelToDocumentXml, wasmSerializeDocx } from "@extend-ai/react-docx-wasm";
import { prepareModelForSerialization } from "./prepare-model";
export { prepareModelForSerialization };

export async function modelToDocumentXml(
  model: DocModel,
  basePackage?: OoxmlPackage
): Promise<string> {
  await initWasm();
  const xml = await wasmModelToDocumentXml(
    prepareModelForSerialization(retainSourceDrawingXml(model, basePackage)),
    basePackage ? mapsToWasmPackage(basePackage) : undefined
  );
  return bodyRanges(model, basePackage)?.restore(xml) ?? xml;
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
  basePackage = withRevisionLinks(basePackage,model.metadata.sourcePartNames?.document,model.metadata.revisionLinks);
  basePackage = withLists(model, basePackage);
  const bytes = await wasmSerializeDocx(prepareModelForSerialization(retainSourceDrawingXml(model, basePackage)), basePackage ? mapsToWasmPackage(basePackage) : undefined);
  const ranges = bodyRanges(model, basePackage);
  if (!ranges) return bytes;
  const pkg = await parseDocx(bytes);
  const part = pkg.parts.get(ranges.name);
  if (!part) return bytes;
  const content = ranges.restore(part.content);
  if (content === part.content) return bytes;
  pkg.parts.set(ranges.name, { ...part, content });
  return packageToArrayBuffer(pkg);
}

export async function canPreserveImagePaintSource(
  image: ImageRunNode,
  basePackage?: OoxmlPackage,
  ownerPartName?: string
): Promise<boolean> {
  return wasmCanPreserveImagePaintSource(
    image, basePackage ? mapsToWasmPackage(basePackage) : undefined, ownerPartName
  );
}
