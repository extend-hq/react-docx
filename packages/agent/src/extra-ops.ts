import type { DocModel } from "@extend-ai/react-docx-doc-model";
import type { DocxApplyOpsOptions } from "./apply";
import { invalid, type OpDefinition, type Step } from "./op-core";
import type { DocxOp } from "./types";
import * as header from "./header-ops";
import * as image from "./image-ops";
import * as drawing from "./drawing-ops";
import * as table from "./table-ops";
import * as layout from "./layout-ops";
import * as field from "./field-ops";
import * as note from "./note-ops";
import * as review from "./review-ops";
import * as rich from "./rich-ops";
import * as style from "./style-ops";

const families = [header, image, drawing, table, layout, field, note, review, rich, style] as const;
type Family = (typeof families)[number];
export type ExtraOp =
  | header.Op | image.Op | drawing.Op | table.Op | layout.Op
  | field.Op | note.Op | review.Op | rich.Op | style.Op;
type Name = ExtraOp["op"];

const handlers = new Map<Name, Family>();
export const extraDefinitions = {} as Record<Name, OpDefinition>;
for (const family of families) {
  for (const [key, definition] of Object.entries(family.definitions)) {
    const name = key as Name;
    if (handlers.has(name)) throw new Error("Duplicate edit operation " + name);
    handlers.set(name, family);
    extraDefinitions[name] = definition;
  }
}
export const OP_NAMES = [
  "replaceText",
  "setText",
  "insertParagraphs",
  "deleteBlock",
  "setParagraphStyle",
  "formatText",
  "insertTable",
  "editTable",
  "formatTableCells",
  "addComment",
  "splitParagraph",
  "joinParagraphs",
  ...handlers.keys(),
] as const;

export function isExtraName(name: unknown): name is Name {
  return typeof name === "string" && handlers.has(name as Name);
}

export function isExtraOp(op: DocxOp): op is ExtraOp {
  return isExtraName(op.op);
}

export function parseExtra(value: Record<string, unknown>, name: Name): ExtraOp {
  const { fields } = extraDefinitions[name];
  for (const key of Object.keys(value)) {
    if (key !== "op" && key !== "ids" && value[key] != null && !fields.includes(key)) {
      throw invalid(`Unexpected field "${key}" for ${name}.`);
    }
  }
  if (value.ids != null && (!Array.isArray(value.ids) ||
      value.ids.some(id => typeof id !== "string" || !id) ||
      new Set(value.ids).size !== value.ids.length)) {
    throw invalid("Expected unique block ids.");
  }
  return handlers.get(name)!.parse(value);
}

export function applyExtra(model: DocModel, op: ExtraOp, options: DocxApplyOpsOptions): Step {
  // The discriminator selects the same family that parsed this operation.
  const family = handlers.get(op.op)!;
  return family.apply(model, op as never, options);
}
