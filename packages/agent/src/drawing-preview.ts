import {
  normalizeDocModel,
  type ChartData,
  type DocModel,
  type ImageRunNode,
  type ParagraphNode,
} from "@extend-ai/react-docx-doc-model";
import { createMinimalDocxPackage } from "@extend-ai/react-docx-ooxml-core";
import { withDrawingParts } from "@extend-ai/react-docx-serializer";
import { mapsToWasmPackage, wasmBuildDocModelFromPackageSync } from "@extend-ai/react-docx-wasm";
import { invalid } from "./op-core";

const ooxml = "http://schemas.openxmlformats.org";
const office = "http://schemas.microsoft.com/office";
export const namespaces = {
  w: ooxml + "/wordprocessingml/2006/main",
  r: ooxml + "/officeDocument/2006/relationships",
  m: ooxml + "/officeDocument/2006/math",
  a: ooxml + "/drawingml/2006/main",
  wp: ooxml + "/drawingml/2006/wordprocessingDrawing",
  c: ooxml + "/drawingml/2006/chart",
  pic: ooxml + "/drawingml/2006/picture",
  mc: ooxml + "/markup-compatibility/2006",
  w14: office + "/word/2010/wordml",
  wp14: office + "/word/2010/wordprocessingDrawing",
  wps: office + "/word/2010/wordprocessingShape",
  wpg: office + "/word/2010/wordprocessingGroup",
  v: "urn:schemas-microsoft-com:vml",
  o: "urn:schemas-microsoft-com:office:office",
};
const declarations = Object.entries(namespaces).map(([key, uri]) => `xmlns:${key}="${uri}"`).join(" ");

export function drawingKind(image: ImageRunNode): "equation" | "chart" | "textBox" | "shape" | undefined {
  if (image.mathMl || image.semanticKind === "formula") return "equation";
  if (image.chartPartName || image.chartData) return "chart";
  if (image.sourceXml?.includes("<wps:wsp") && image.sourceXml.includes("<wps:cNvSpPr/>")) return "shape";
  if (image.syntheticTextBox || image.semanticKind === "text_box") return "textBox";
  if (image.sourceXml?.includes("<wps:wsp")) return "shape";
}

/** Reuse the importer's native preview and story extraction for generated objects. */
export function previewDrawing(runXml: string, chart?: {chartData: ChartData; chartPartName: string}): ImageRunNode {
  const pkg = createMinimalDocxPackage(
    `<w:document ${declarations}><w:body><w:p>${runXml}</w:p><w:sectPr/></w:body></w:document>`
  );
  const base = chart ? withDrawingParts({
    metadata: { headerSections: [], footerSections: [], sourceParts: 1, warnings: [], paragraphStyles: [] },
    nodes: [{type: "paragraph", children: [{type: "image", ...chart}]}],
  }, pkg)! : pkg;
  const model = normalizeDocModel(wasmBuildDocModelFromPackageSync(mapsToWasmPackage(base)) as DocModel);
  const p = model.nodes[0];
  const image = p?.type === "paragraph" && p.children.length === 1 && p.children[0];
  if (!image || image.type !== "image") throw invalid("The drawing could not be rendered.");
  return { ...image, ...chart, paintBounds: undefined };
}

/** Reparsed review markup lacks the in-memory assets of newly authored drawings. */
export function restoreAuthoredDrawings(parsed: ParagraphNode, source: ParagraphNode) {
  for (const image of source.children) {
    if (image.type !== "image" || !image.sourceXml || !/\/drawing\/\d+$/.test(image.blockId ?? "")) continue;
    // The importer normalizes the opening tag, including local namespace declarations.
    const xml = image.sourceXml.replace(/^<w:drawing\b[^>]*>/, "<w:drawing>");
    const at = parsed.children.findIndex(child => child.type === "image" && child.sourceXml === xml);
    if (at < 0) continue;
    parsed.children[at] = image;
    if (parsed.sourceXml && xml !== image.sourceXml) {
      parsed.sourceXml = parsed.sourceXml.replace(xml, () => image.sourceXml!);
    }
  }
}
