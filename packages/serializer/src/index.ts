import { withLists } from "./numbering";
import { withRevisionLinks, retainSourceDrawingXml, type DocModel, type ImageRunNode } from "@extend-ai/react-docx-doc-model";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import { initWasm, wasmCanPreserveImagePaintSource, mapsToWasmPackage, wasmModelToDocumentXml, wasmSerializeDocx } from "@extend-ai/react-docx-wasm";
import { prepareModelForSerialization } from "./prepare-model";

export async function modelToDocumentXml(
  model: DocModel,
  basePackage?: OoxmlPackage
): Promise<string> {
  await initWasm();
  return wasmModelToDocumentXml(
    prepareModelForSerialization(retainSourceDrawingXml(model, basePackage)),
    basePackage ? mapsToWasmPackage(basePackage) : undefined
  );
}

export async function serializeDocModel(
  model: DocModel,
  basePackage?: OoxmlPackage
): Promise<OoxmlPackage> {
  await initWasm();
  const bytes = await serializeDocx(model, basePackage);
  const { parseDocx } = await import("@extend-ai/react-docx-ooxml-core");
  return parseDocx(bytes);
}

export async function serializeDocx(
  model: DocModel,
  basePackage?: OoxmlPackage
): Promise<ArrayBuffer> {
  await initWasm();
  basePackage = withRevisionLinks(basePackage,model.metadata.sourcePartNames?.document,model.metadata.revisionLinks);
  basePackage = withLists(model, basePackage);
  return wasmSerializeDocx(prepareModelForSerialization(retainSourceDrawingXml(model, basePackage)), basePackage ? mapsToWasmPackage(basePackage) : undefined);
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
