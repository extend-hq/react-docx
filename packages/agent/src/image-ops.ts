import {
  allocateBlockId,
  escapeXmlText,
  imageDataSource,
  setXmlAttribute,
  type DocModel,
  type ImageCrop,
  type ImageRunNode,
  type ParagraphNode,
} from "@extend-ai/react-docx-doc-model";
import { currentParagraphXml, replaceTableCellParagraph } from "@extend-ai/react-docx-editor-ops";
import { decodeImageInput } from "./image-input";
import {
  blockId,
  invalid,
  isRecord,
  OpFailure,
  parseQuote,
  quoteTarget,
  refuseLoss,
  unchanged,
  type DocxApplyOpsOptions,
  type OpDefinition,
  type Step,
} from "./op-core";
import { protectedKindsInParagraph, protectedKindsInTableFrame } from "./protect";
import { xmlTree } from "./revision-xml";
import { paragraphText } from "./text";
import type { JsonSchema } from "./tool";
import type { DocxBlockTarget } from "./types";

const wrapping = [
  "inline",
  "square",
  "tight",
  "through",
  "topAndBottom",
  "behindText",
  "inFrontOfText",
] as const;
const horizontal = [
  "page",
  "margin",
  "column",
  "character",
  "leftMargin",
  "rightMargin",
  "insideMargin",
  "outsideMargin",
] as const;
const vertical = [
  "page",
  "margin",
  "paragraph",
  "line",
  "topMargin",
  "bottomMargin",
  "insideMargin",
  "outsideMargin",
] as const;
type Position = Omit<
  NonNullable<ImageRunNode["floating"]>,
  "behindDocument" | "wrapType" | "horizontalRelativeTo" | "verticalRelativeTo"
> & {
  horizontalRelativeTo?: (typeof horizontal)[number];
  verticalRelativeTo?: (typeof vertical)[number];
};
type Style = Position & {
  alt?: string;
  widthPx?: number;
  heightPx?: number;
  wrap?: (typeof wrapping)[number];
  crop?: ImageCrop;
};
type Source = { dataBase64: string; contentType?: string } | { assetId: string };
type Target = { index: number };
type Placement = { placement?: "before" | "after" };

export type Op =
  | ({ op: "insertImage"; image: Source & Style & Placement } & DocxBlockTarget)
  | ({ op: "moveImage"; next: string; image: Target & Style & Placement } & DocxBlockTarget)
  | { op: "replaceImage"; block: string; image: Target & Source & Style }
  | { op: "deleteImage"; block: string; image: Target }
  | { op: "resizeImage"; block: string; image: Target & Pick<Style, "widthPx" | "heightPx"> }
  | { op: "formatImage"; block: string; image: Target & Style };

const fraction = { type: "number", minimum: 0, exclusiveMaximum: 1 };
const cropFields = {
  leftFraction: fraction,
  rightFraction: fraction,
  topFraction: fraction,
  bottomFraction: fraction,
};
const dimension = { type: "number", minimum: 1, maximum: 65535 };
const offset = { type: "number", minimum: -200000, maximum: 200000 };
const gap = { type: "number", minimum: 0, maximum: 65535 };
const choice = (values: readonly string[]) => ({ type: "string", enum: [...values] });
const positionFields = {
  xPx: offset,
  yPx: offset,
  horizontalRelativeTo: choice(horizontal),
  verticalRelativeTo: choice(vertical),
  horizontalAlign: choice(["left", "center", "right", "inside", "outside"]),
  verticalAlign: choice(["top", "center", "bottom", "inside", "outside"]),
  wrapText: choice(["bothSides", "left", "right", "largest"]),
  distLPx: gap,
  distRPx: gap,
  distTPx: gap,
  distBPx: gap,
  zIndex: { type: "integer", minimum: 0, maximum: 2147483647 },
};
const sizes = { widthPx: dimension, heightPx: dimension };
const styleFields = {
  ...sizes,
  alt: { type: "string", maxLength: 4096 },
  wrap: choice(wrapping),
  crop: {
    type: "object",
    additionalProperties: false,
    properties: cropFields,
    description: "Fractions to remove from each edge. Omitted edges reset to zero. Use {} to reset all.",
  },
  ...positionFields,
};
const sourceFields = {
  assetId: { type: "string", description: "Image supplied by the host." },
  dataBase64: { type: "string", description: "Base64 PNG, JPEG, GIF or BMP, up to 16 MiB." },
  contentType: { type: "string", description: "Optional image MIME type." },
};
const target = {
  index: { type: "integer", minimum: 1, description: "1-based image index in the paragraph." },
};
const placement = choice(["before", "after"]);
const fields = {
  insertImage: { ...sourceFields, ...styleFields, placement },
  moveImage: { ...target, ...styleFields, placement },
  replaceImage: { ...target, ...sourceFields, ...styleFields },
  formatImage: { ...target, ...styleFields },
  resizeImage: { ...target, ...sizes },
  deleteImage: target,
};

function definition(op: Op["op"], label: string, help: string): OpDefinition {
  return {
    label,
    help,
    fields:
      op === "insertImage"
        ? ["block", "find", "occurrence", "image"]
        : op === "moveImage"
        ? ["block", "next", "find", "occurrence", "image"]
        : ["block", "image"],
    properties: { image: { type: "object", additionalProperties: false, properties: fields[op] } },
  };
}

export const definitions: Record<Op["op"], OpDefinition> = {
  insertImage: definition(
    "insertImage",
    "Insert picture",
    "Insert a picture after find or at paragraph end. image.placement can be before. Optional size, alt and layout."
  ),
  moveImage: definition(
    "moveImage",
    "Move picture",
    "Move image.index from block into next within one story. With find, insert after the quote in next. Otherwise append. image.placement can be before."
  ),
  replaceImage: definition(
    "replaceImage",
    "Replace picture",
    "Replace the picture at image.index. Retain the current frame unless overridden."
  ),
  deleteImage: definition("deleteImage", "Delete picture", "Remove image.index from the paragraph."),
  resizeImage: definition(
    "resizeImage",
    "Resize picture",
    "Set image.index and widthPx or heightPx. Set both to change the aspect ratio."
  ),
  formatImage: definition(
    "formatImage",
    "Format picture",
    "Set image.index and its alt, crop, size, wrap, alignment or position. Offsets use pixels."
  ),
};

type FieldSchema = JsonSchema & { minimum?: number; maximum?: number; exclusiveMaximum?: number };

function checkFields(input: Record<string, unknown>, fields: Record<string, FieldSchema>): void {
  for (const [key, value] of Object.entries(input)) {
    const spec = fields[key];
    if (!Object.hasOwn(fields, key)) throw invalid(`Unexpected image property "${key}".`);
    if (key === "crop") {
      if (!isRecord(value)) throw invalid("image.crop must contain edge fractions.");
      checkFields(value, cropFields);
      const crop = value as ImageCrop;
      const units = (v = 0) => Math.round(v * 100000);
      if (
        units(crop.leftFraction) + units(crop.rightFraction) >= 100000 ||
        units(crop.topFraction) + units(crop.bottomFraction) >= 100000
      )
        throw invalid("The crop must leave a visible part of the picture.");
    } else if (spec.type === "string") {
      if (
        typeof value !== "string" ||
        (Array.isArray(spec.enum) && !spec.enum.includes(value)) ||
        (key === "alt" && (value.length > 4096 || /[\x00-\x1f\ud800-\udfff\ufffe\uffff]/u.test(value)))
      )
        throw invalid(`Invalid image.${key}.`);
    } else if (
      typeof value !== "number" ||
      !Number.isFinite(value) ||
      (spec.type === "integer" && !Number.isSafeInteger(value)) ||
      (typeof spec.minimum === "number" && value < spec.minimum) ||
      (typeof spec.maximum === "number" && value > spec.maximum) ||
      (typeof spec.exclusiveMaximum === "number" && value >= spec.exclusiveMaximum)
    ) {
      throw invalid(`Invalid image.${key}.`);
    }
  }
}

const hasPosition = (image: object) => Object.keys(positionFields).some((k) => Object.hasOwn(image, k));

export function parse(value: Record<string, unknown>): Op {
  const { op, image } = value;
  if (!isRecord(image)) throw invalid("Supply an image object.");
  const block = blockId(value, "block", true);
  if (op !== "insertImage" && !Object.hasOwn(image, "index"))
    throw invalid("Supply image.index from a read of the paragraph.");
  if (op === "insertImage" || op === "replaceImage") {
    if (image.assetId != null)
      throw invalid("Resolve image.assetId through the host or supply image.dataBase64.");
    if (!image.dataBase64) throw invalid("Supply an image using assetId or dataBase64.");
  }
  checkFields(image, fields[op as Op["op"]]);
  if (op === "formatImage" && Object.keys(image).length <= 1)
    throw invalid("Specify at least one picture formatting change.");
  if (op === "resizeImage" && !image.widthPx && !image.heightPx)
    throw invalid("Supply widthPx or heightPx to resize an image.");
  if (image.wrap === "inline" && hasPosition(image))
    throw invalid("Inline pictures cannot have floating positions.");
  if ((image.xPx != null && image.horizontalAlign) || (image.yPx != null && image.verticalAlign))
    throw invalid("Choose an offset or an alignment on each axis.");
  if (value.occurrence != null && value.find == null) throw invalid("occurrence requires find.");
  const anchor = value.find == null ? { block } : parseQuote(value);
  const destination = op === "moveImage" ? { next: blockId(value, "next", true) } : {};
  return { op, ...anchor, ...destination, image: { ...image } } as Op;
}

function position(old: ImageRunNode["floating"], style: Style): ImageRunNode["floating"] {
  if (style.wrap === "inline") return undefined;
  if (!style.wrap && !hasPosition(style)) return old;
  const next: NonNullable<ImageRunNode["floating"]> = {
    horizontalRelativeTo: "column",
    verticalRelativeTo: "paragraph",
    distLPx: 8,
    distRPx: 8,
    distTPx: 2,
    distBPx: 4,
    wrapType: "square",
    wrapText: "bothSides",
    ...old,
  };
  if (style.wrap) {
    const behind = style.wrap === "behindText";
    next.wrapType = style.wrap === "behindText" || style.wrap === "inFrontOfText" ? "none" : style.wrap;
    next.behindDocument = behind;
    if (behind) next.zIndex = 0;
    else if (!next.zIndex) next.zIndex = 251658240;
  }
  if (style.xPx != null) delete next.horizontalAlign;
  if (style.yPx != null) delete next.verticalAlign;
  if (style.horizontalAlign) delete next.xPx;
  if (style.verticalAlign) delete next.yPx;
  for (const key of Object.keys(positionFields)) {
    if (Object.hasOwn(style, key)) Object.assign(next, { [key]: style[key as keyof Position] });
  }
  return next;
}

// Import can render a crop into the preview while keeping the original bytes.
// Edit the original, since applying a second crop to the preview changes the frame.
function cropOf(image?: ImageRunNode) {
  return image?.crop ?? image?.presentation?.sourceRectangle;
}

function originalRaster(image: ImageRunNode) {
  const extension = image.partName?.split(".").at(-1)?.toLowerCase();
  const mime = extension === "jpg" ? "jpeg" : extension;
  if (mime && ["png", "jpeg", "gif", "bmp", "tif", "tiff"].includes(mime)) {
    const contentType = "image/" + (mime === "tif" ? "tiff" : mime);
    const src = imageDataSource({ data: image.data, contentType });
    if (src) return { contentType, src, presentation: undefined };
  }
  throw new OpFailure("unsupported_target", "Cannot recover the underlying picture for this crop.");
}

function picture(image: Style & Partial<Source>, old?: ImageRunNode): ImageRunNode {
  const next: ImageRunNode = { type: "image", blockId: old?.blockId ?? allocateBlockId() };
  let width = old?.widthPx;
  let height = old?.heightPx;
  if ("dataBase64" in image && image.dataBase64) {
    try {
      const decoded = decodeImageInput(image.dataBase64, image.contentType);
      Object.assign(next, decoded);
      if (!width || !height || image.widthPx || image.heightPx) {
        width = Math.min(decoded.widthPx, 240);
        height = (width * decoded.heightPx) / decoded.widthPx;
      }
    } catch (error) {
      throw invalid(error instanceof Error ? error.message : "Invalid image data.");
    }
  } else {
    Object.assign(next, old);
    if (old?.presentation?.transformApplied && (cropOf(old) || image.crop))
      Object.assign(next, originalRaster(old));
  }
  if (image.widthPx && image.heightPx) {
    next.widthPx = image.widthPx;
    next.heightPx = image.heightPx;
  } else if (width && height) {
    next.widthPx = image.widthPx ?? (image.heightPx ? (image.heightPx * width) / height : width);
    next.heightPx = image.heightPx ?? (image.widthPx ? (image.widthPx * height) / width : height);
  } else {
    throw new OpFailure("unsupported_target", "Supply both image dimensions for an unsized picture.");
  }
  if (next.widthPx > 200000 || next.heightPx > 200000)
    throw invalid("The resulting image dimensions are too large.");
  next.floating = position(old?.floating, image);
  next.alt = image.alt ?? old?.alt ?? "";
  next.crop = image.crop ? { ...image.crop } : cropOf(old);
  if (next.crop && !Object.values(next.crop).some(Boolean)) delete next.crop;
  delete next.sourceXml;
  return next;
}

function insertAt(p: ParagraphNode, at: number, child: ImageRunNode): ParagraphNode["children"] {
  const children = p.children.slice();
  let offset = 0;
  for (const [i, run] of children.entries()) {
    const length =
      run.type === "text"
        ? run.text.length
        : run.type === "image"
        ? 0
        : paragraphText({ type: "paragraph", children: [run] }).length;
    if (offset === at) {
      children.splice(i, 0, child);
      return children;
    }
    if (at < offset + length) {
      if (run.type !== "text" || run.noteReference || run.fieldInstruction)
        throw new OpFailure("unsupported_target", "Cannot place a picture inside a field or reference.");
      if (/[\ud800-\udbff]/.test(run.text[at - offset - 1]))
        throw invalid("Cannot split a character when anchoring a picture.");
      children.splice(i, 1, { ...run, text: run.text.slice(0, at - offset) }, child, {
        ...run,
        text: run.text.slice(at - offset),
      });
      return children;
    }
    offset += length;
  }
  children.push(child);
  return children;
}

function editablePicture(image: ImageRunNode): boolean {
  if (
    image.chartData ||
    image.chartPartName ||
    image.contentNodes ||
    image.syntheticTextBox ||
    image.mathMl ||
    image.model3d ||
    image.paintBounds ||
    (image.semanticKind && image.semanticKind !== "image" && image.semanticKind !== "picture")
  )
    return false;
  if (image.sourceXml && !/<(?:pic:pic|v:imagedata)\b/.test(image.sourceXml)) return false;
  return !!(image.src || image.data || image.partName);
}

// For a local property edit keep the imported picture and the surrounding runs.
// Only a standalone drawing in a direct run is safe to replace this way.
function patchSource(p: ParagraphNode, old: ImageRunNode, next?: ImageRunNode): string | undefined {
  const xml = currentParagraphXml(p);
  if (!xml || !old.sourceXml) return;
  if (
    next &&
    (next.floating !== old.floating ||
      next.partName !== old.partName ||
      (next.crop !== old.crop && next.crop !== cropOf(old)) ||
      next.src !== old.src)
  )
    return;
  const tree = xmlTree(xml);
  const copies = p.children.filter((child) => child.type === "image" && child.sourceXml === old.sourceXml);
  const matches = tree.elements.filter((el) => el.tagName === "w:drawing" && tree.raw(el) === old.sourceXml);
  const drawing = matches[copies.indexOf(old)];
  if (!drawing || matches.length !== copies.length) return;
  const run = tree.children(tree.root).find((el) => el.start === drawing.parentStart && el.tagName === "w:r");
  if (!run) return;
  if (!next) return xml.slice(0, drawing.start) + xml.slice(drawing.end);
  const source = xmlTree(old.sourceXml);
  const extent = source.elements.find((el) => el.tagName === "wp:extent");
  const description = source.elements.find((el) => el.tagName === "wp:docPr");
  const transform = source.elements.find((el) => el.tagName === "a:xfrm");
  if (description && next.widthPx === old.widthPx && next.heightPx === old.heightPx && next.alt !== old.alt) {
    const tag = setXmlAttribute(description.openTag, "descr", escapeXmlText(next.alt ?? "")
      .replaceAll('"', "&quot;").replaceAll("'", "&apos;"));
    const updated = old.sourceXml.slice(0, description.start) + tag + old.sourceXml.slice(description.openEnd);
    next.sourceXml = updated;
    return xml.slice(0, drawing.start) + updated + xml.slice(drawing.end);
  }
  if (!extent || !description || !transform) return;
  const localExtent = source.children(transform).find((el) => el.tagName === "a:ext");
  if (!localExtent) return;
  let updated = old.sourceXml;
  for (const el of [extent, localExtent, description].sort((a, b) => b.start - a.start)) {
    const tag =
      el === description
        ? setXmlAttribute(
            el.openTag,
            "descr",
            escapeXmlText(next.alt ?? "")
              .replaceAll('"', "&quot;")
              .replaceAll("'", "&apos;")
          )
        : setXmlAttribute(
            setXmlAttribute(el.openTag, "cx", String(Math.round(next.widthPx! * 9525))),
            "cy",
            String(Math.round(next.heightPx! * 9525))
          );
    updated = updated.slice(0, el.start) + tag + updated.slice(el.openEnd);
  }
  next.sourceXml = updated;
  return xml.slice(0, drawing.start) + updated + xml.slice(drawing.end);
}

type Selection = ReturnType<typeof quoteTarget>;
type PlacementOp = Extract<Op, { op: "moveImage" | "insertImage" }>;

function place(p: ParagraphNode, located: Selection["located"], op: PlacementOp, picture: ImageRunNode) {
  if (op.image.placement === "before") return insertAt(p, located.start, picture);
  if (op.find) return insertAt(p, located.end, picture);
  return [...p.children, picture];
}

function write(
  model: DocModel,
  op: Op,
  options: DocxApplyOpsOptions,
  { index, entry }: Selection,
  children: ParagraphNode["children"],
  sourceXml?: string
): Step {
  const source = entry.node;
  if (!sourceXml) {
    const lost = protectedKindsInParagraph(source);
    if (
      children.some(
        (child) =>
          child.type === "image" && !editablePicture(child) && !/\/drawing\/\d+$/.test(child.blockId ?? "")
      )
    )
      lost.push("drawing");
    refuseLoss(lost, options, index, entry);
  }
  const rewritten = source.sourceXml && !sourceXml ? [entry.id] : [];
  const paragraph: ParagraphNode = {
    ...source,
    children,
    sourceXml,
    sourceTextPatch: undefined,
    sourceRunProvenance: undefined,
  };
  if (entry.cellPath) {
    const { rowIndex, cellIndex } = entry.cellPath;
    const next = replaceTableCellParagraph(model, entry.bodyIndex, rowIndex, cellIndex, source, paragraph, {
      matchByPosition: true,
      onDiscardSource: (table) => {
        const lost = protectedKindsInTableFrame(table);
        if (table.reviewRows?.length) lost.push("trackedChange");
        refuseLoss(lost, options, index, entry);
        if (table.sourceXml && table.blockId) rewritten.push(table.blockId);
      },
    });
    if (next === model) throw new OpFailure("unsupported_target", "Cannot locate the cell paragraph.");
    model = next;
  } else {
    const nodes = model.nodes.slice();
    nodes[entry.bodyIndex] = paragraph;
    model = { ...model, nodes };
  }
  return { model, result: { op: op.op, changed: [entry.id], created: [], removed: [] }, rewritten };
}

export function apply(model: DocModel, op: Op, options: DocxApplyOpsOptions): Step {
  const source = quoteTarget(model, op.op === "moveImage" ? { block: op.block } : op);
  const { node, id } = source.entry;
  if (op.op === "insertImage") {
    const children = place(node, source.located, op, picture(op.image));
    return write(model, op, options, source, children);
  }

  const children = node.children.slice();
  let current = 0;
  const i = children.findIndex((child) => child.type === "image" && ++current === op.image.index);
  const old = children[i];
  if (!old || old.type !== "image" || !editablePicture(old))
    throw new OpFailure(
      "unsupported_target",
      "No editable picture at image.index. Read this paragraph's images again.",
      { block: id }
    );

  if (op.op === "deleteImage" || op.op === "moveImage") {
    children.splice(i, 1);
    const remove = () => {
      if (!children.length) children.push({ type: "text", text: "" });
      return write(model, op, options, source, children, patchSource(node, old));
    };
    if (op.op === "deleteImage") return remove();

    const destination = { block: op.next, find: op.find, occurrence: op.occurrence };
    const target = quoteTarget(model, destination, source.index);
    const styled = Object.keys(op.image).some((key) => Object.hasOwn(styleFields, key));
    const moved = styled ? picture(op.image, old) : old;
    if (target.entry.node === node) {
      const placed = place({ ...node, children }, target.located, op, moved);
      if (placed.length === node.children.length && placed.every((run, j) => run === node.children[j]))
        return unchanged(op.op, model);
      return write(model, op, options, source, placed);
    }

    const removed = remove();
    const into = quoteTarget(removed.model, destination);
    const placed = place(into.entry.node, into.located, op, moved);
    const added = write(removed.model, op, options, into, placed);
    return {
      ...added,
      result: { ...added.result, changed: [id, into.entry.id] },
      rewritten: [...new Set([...(removed.rewritten ?? []), ...(added.rewritten ?? [])])],
    };
  }

  const altOnly = op.op === "formatImage" && op.image.alt !== undefined &&
    Object.keys(op.image).every(key => key === "index" || key === "alt");
  const next = altOnly ? { ...old, alt: op.image.alt } : picture(op.image, old);
  if (
    next.src === old.src &&
    next.widthPx === old.widthPx &&
    next.heightPx === old.heightPx &&
    next.alt === (old.alt ?? "") &&
    JSON.stringify(next.crop) === JSON.stringify(cropOf(old)) &&
    JSON.stringify(next.floating) === JSON.stringify(old.floating)
  )
    return unchanged(op.op, model);
  children[i] = next;
  const sourceXml = op.op !== "replaceImage" ? patchSource(node, old, next) : undefined;
  if (altOnly && !sourceXml) delete next.sourceXml;
  return write(model, op, options, source, children, sourceXml);
}
