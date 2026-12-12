import type { DocModel, DocNode, ImageRunNode } from "./types";
import { normalizeDocModel } from "./normalize";
import { mapsToWasmPackage, wasmBuildDocModelFromPackageSync } from "@extend-ai/react-docx-wasm";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";

interface CachedDrawing {
  owner: string;
  paragraphXml: string;
  image: ImageRunNode;
}

function* cachedDrawings(model: DocModel): Generator<CachedDrawing> {
  function* visit(nodes: DocNode[], owner: string): Generator<CachedDrawing> {
    for (const node of nodes) {
      if (node.type === "table") {
        for (const row of node.rows) {
          for (const cell of row.cells) yield* visit(cell.nodes, owner);
        }
      } else if (node.sourceXml && !node.sourceTextPatch && !node.children.some(child => child.type === "form-field")) {
        for (const image of node.children) {
          if (image.type === "image" && image.paintBounds && image.sourceXml &&
              node.sourceXml.includes(image.sourceXml)) {
            yield { owner, paragraphXml: node.sourceXml, image };
          }
        }
      }
    }
  }
  yield* visit(model.nodes, "");
  const { headerSections, footerSections, sections } = model.metadata;
  for (const story of [...headerSections, ...footerSections,
    ...(sections ?? []).flatMap(section => [...section.headerSections, ...section.footerSections])]) {
    yield* visit(story.nodes, story.partName.replace(/^\//, ""));
  }
}

function sameProjection(left: unknown, right: unknown): boolean {
  if (left === right) return true;
  if (!left || !right || typeof left !== "object" || typeof right !== "object") return false;
  if (left instanceof Uint8Array || right instanceof Uint8Array) {
    return left instanceof Uint8Array && right instanceof Uint8Array &&
      left.length === right.length && left.every((byte, i) => byte === right[i]);
  }
  if (Array.isArray(left) || Array.isArray(right)) {
    return Array.isArray(left) && Array.isArray(right) && left.length === right.length &&
      left.every((value, i) => sameProjection(value, right[i]));
  }
  const a = left as Record<string, unknown>;
  const b = right as Record<string, unknown>;
  return [...new Set([...Object.keys(a), ...Object.keys(b)])].every(
    key => key === "blockId" || sameProjection(a[key], b[key])
  );
}

type DrawingIndex = Map<string, Map<string, ImageRunNode[]>>;
const sourceDrawings = new WeakMap<OoxmlPackage, DrawingIndex>();

function indexDrawings(pkg: OoxmlPackage): DrawingIndex {
  const index: DrawingIndex = new Map();
  const model = normalizeDocModel(wasmBuildDocModelFromPackageSync(mapsToWasmPackage(pkg)) as DocModel);
  for (const { owner, paragraphXml, image } of cachedDrawings(model)) {
    const story = index.get(owner) ?? new Map<string, ImageRunNode[]>();
    index.set(owner, story);
    const drawings = story.get(paragraphXml) ?? [];
    drawings.push(image);
    story.set(paragraphXml, drawings);
  }
  return index;
}

// A retained paragraph emits its original drawing XML. Its preview's paint
// bounds only describe browser layout. Edited drawings still need validation.
export function retainSourceDrawingXml(model: DocModel, pkg?: OoxmlPackage): DocModel {
  if (!pkg) return model;
  const drawings = [...cachedDrawings(model)];
  if (!drawings.length) return model;
  let index = sourceDrawings.get(pkg);
  if (!index) {
    index = indexDrawings(pkg);
    sourceDrawings.set(pkg, index);
  }
  const retained = drawings.map(({ owner, paragraphXml, image }) =>
    index.get(owner)?.get(paragraphXml)?.some(original => sameProjection(original, image))
  );
  if (!retained.some(Boolean)) return model;

  const snapshot = structuredClone(model);
  const copies = [...cachedDrawings(snapshot)];
  const needsValidation = new Set(copies.filter((_, i) => !retained[i]).map(drawing => drawing.image));
  for (const { image } of copies) {
    if (!needsValidation.has(image)) delete image.paintBounds;
  }
  return snapshot;
}
