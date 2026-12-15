import {
  scanBalancedXml,
  type DocModel,
  type DocNode,
  type ImageCrop,
  type ImageRunNode,
} from "@extend-ai/react-docx-doc-model";

function* rebuiltPictures(model: DocModel): Generator<ImageRunNode> {
  function* visit(nodes: DocNode[]): Generator<ImageRunNode> {
    for (const node of nodes) {
      if (node.type === "table") {
        for (const row of node.rows) for (const cell of row.cells) yield* visit(cell.nodes);
      } else {
        for (const child of node.children) {
          if (child.type !== "image" || child.sourceXml || child.paintBounds) continue;
          const wrap = child.floating?.wrapType;
          if (child.crop || wrap === "tight" || wrap === "through") yield child;
        }
      }
    }
  }
  const meta = model.metadata;
  yield* visit(model.nodes);
  for (const story of [
    ...meta.headerSections,
    ...meta.footerSections,
    ...(meta.sections ?? []).flatMap((section) => [...section.headerSections, ...section.footerSections]),
    ...(meta.footnotes ?? []),
    ...(meta.endnotes ?? []),
    ...(meta.comments ?? []),
  ]) {
    if (story.nodes) yield* visit(story.nodes);
  }
}

function cropXml(crop: ImageCrop): string {
  const attributes = Object.entries({
    l: crop.leftFraction,
    t: crop.topFraction,
    r: crop.rightFraction,
    b: crop.bottomFraction,
  }).flatMap(([key, value]) =>
    value !== undefined && Number.isFinite(value) ? [` ${key}="${Math.round(value * 100000)}"`] : []
  );
  return `<a:srcRect${attributes.join("")}/>`;
}

const polygon =
  '<wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon>';

// Fresh DrawingML from the native writer omits the crop rectangle and wrapping
// polygon. Mark only affected anchors in the export snapshot so shared media,
// repeated descriptions and other drawing types cannot shift the selection.
export function prepareImageEdits(model: DocModel) {
  const active = !rebuiltPictures(model).next().done;
  if (!active) return { model, active, restore: (xml: string) => xml };

  const snapshot = structuredClone(model);
  const edits = new Map<string, ImageRunNode>();
  const prefix = `docx-picture-${Math.random().toString(36).slice(2)}-`;
  const seen = new Set<ImageRunNode>();
  for (const picture of rebuiltPictures(snapshot)) {
    if (seen.has(picture)) continue;
    seen.add(picture);
    const key = `${prefix}${edits.size}:`;
    edits.set(key, picture);
    picture.alt = key + (picture.alt ?? "");
  }

  function restore(xml: string): string {
    if (!xml.includes(prefix)) return xml;
    const { elements, malformed } = scanBalancedXml(xml);
    if (malformed) throw new Error("Unable to restore picture formatting in malformed XML.");
    const parents = new Map<number, string>();
    for (const el of elements) {
      if (el.tagName !== "wp:docPr" || el.parentStart === undefined) continue;
      const start = el.openTag.indexOf(prefix);
      if (start < 0) continue;
      const key = el.openTag.slice(start, el.openTag.indexOf(":", start) + 1);
      if (edits.has(key)) parents.set(el.parentStart, key);
    }
    let result = "";
    let cursor = 0;
    for (const el of elements) {
      const key = parents.get(el.start);
      if (!key) continue;
      const { crop } = edits.get(key)!;
      let drawing = xml.slice(el.start, el.end).replace(key, "");
      if (crop) drawing = drawing.replace("<a:stretch>", () => cropXml(crop) + "<a:stretch>");
      drawing = drawing.replace(
        /<(wp:wrap(?:Tight|Through))([^>]*)\/>/,
        (_, tag, attrs) => `<${tag}${attrs}>${polygon}</${tag}>`
      );
      result += xml.slice(cursor, el.start) + drawing;
      cursor = el.end;
    }
    result += xml.slice(cursor);
    if (result.includes(prefix))
      throw new Error("Unable to locate an edited picture in the exported document.");
    return result;
  }

  return { model: snapshot, active, restore };
}
