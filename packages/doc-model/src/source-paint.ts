import type { DocModel, DocNode, ImageRunNode } from "./types";
import { normalizeImportedDocModel } from "./normalize";
import { scanBalancedXml } from "./xml";
import { mapsToWasmPackage, wasmBuildDocModelFromPackageSync } from "@extend-ai/react-docx-wasm";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";

interface CachedDrawing {
  owner: string;
  paragraphXml: string;
  paragraphId?: string;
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
            yield { owner, paragraphXml: node.sourceXml, paragraphId: node.blockId, image };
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

interface StoryIndex {
  byParagraph: Map<string, ImageRunNode[]>;
  byId: Map<string, CachedDrawing>;
}

type DrawingIndex = Map<string, StoryIndex>;
const sourceDrawings = new WeakMap<OoxmlPackage, DrawingIndex>();

function drawingPath({ image, paragraphId }: CachedDrawing): string | undefined {
  if (paragraphId?.startsWith("docx:") && image.blockId?.startsWith(paragraphId + "/child/"))
    return image.blockId.replace(/^docx:[^/]+\//, "");
}

function indexDrawings(pkg: OoxmlPackage): DrawingIndex {
  const index: DrawingIndex = new Map();
  const model = normalizeImportedDocModel(wasmBuildDocModelFromPackageSync(mapsToWasmPackage(pkg)) as DocModel);
  for (const drawing of cachedDrawings(model)) {
    const { owner, paragraphXml, image } = drawing;
    const story = index.get(owner) ?? { byParagraph: new Map(), byId: new Map() };
    index.set(owner, story);
    const drawings = story.byParagraph.get(paragraphXml) ?? [];
    drawings.push(image);
    story.byParagraph.set(paragraphXml, drawings);
    const path = drawingPath(drawing);
    if (path) story.byId.set(path, drawing);
  }
  return index;
}

// A neighboring run may have changed. Retain the original drawing only if its
// imported identity, full projection and unambiguous live markup still agree.
function retainsDrawing(story: StoryIndex | undefined, drawing: CachedDrawing): boolean {
  if (!story) return false;
  const { paragraphXml, image } = drawing;
  if (story.byParagraph.get(paragraphXml)?.some(original => sameProjection(original, image))) return true;
  const path = drawingPath(drawing);
  const original = path && story.byId.get(path);
  if (!original || !sameProjection(original.image, image)) return false;
  const source = image.sourceXml!;
  const start = paragraphXml.indexOf(source);
  if (start < 0 || start !== paragraphXml.lastIndexOf(source)) return false;
  const scan = scanBalancedXml(paragraphXml);
  if (scan.malformed || scan.elements[0]?.tagName !== "w:p") return false;
  const element = scan.elements.find(el => el.start === start && el.end === start + source.length);
  if (!element) return false;
  let run = element.tagName === "w:r" ? element : scan.elements.find(el => el.start === element.parentStart);
  if (run?.tagName === "mc:Choice" || run?.tagName === "mc:Fallback") {
    const branch = run;
    const wrapper = scan.elements.find(el => el.start === branch.parentStart);
    if (!wrapper || wrapper.tagName !== "mc:AlternateContent" ||
        !original.paragraphXml.includes(paragraphXml.slice(wrapper.start, wrapper.end))) return false;
    run = scan.elements.find(el => el.start === wrapper.parentStart);
  }
  return run?.tagName === "w:r" && run.parentStart === scan.elements[0].start;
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
  const retained = drawings.map(drawing => retainsDrawing(index.get(drawing.owner), drawing));
  if (!retained.some(Boolean)) return model;

  const snapshot = structuredClone(model);
  const copies = [...cachedDrawings(snapshot)];
  const needsValidation = new Set(copies.filter((_, i) => !retained[i]).map(drawing => drawing.image));
  for (const { image } of copies) {
    if (!needsValidation.has(image)) delete image.paintBounds;
  }
  return snapshot;
}
