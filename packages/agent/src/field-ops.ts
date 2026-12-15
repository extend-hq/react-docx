import {
  decodeXmlText,
  escapeXmlText,
  normalizeDocModel,
  xmlAttribute,
  type DocModel,
  type ParagraphNode,
  type XmlElementRange as Element,
} from "@extend-ai/react-docx-doc-model";
import {
  currentParagraphXml,
  provenanceOf,
  replaceTableCellParagraph,
} from "@extend-ai/react-docx-editor-ops";
import { createMinimalDocxPackage } from "@extend-ai/react-docx-ooxml-core";
import { mapsToWasmPackage, wasmBuildDocModelFromPackageSync } from "@extend-ai/react-docx-wasm";
import { editingDocument, editingStory } from "./stories";
import { indexDocxBlocks, type DocxBlockIndex } from "./blocks";
import {
  editControl,
  insertControl,
  readControl,
  removeControl,
  textXml,
  type ControlConfig,
} from "./field-controls";
import {
  blockId,
  invalid,
  parseQuote,
  quoteTarget,
  requireParagraph,
  refuseLoss,
  unchanged,
  type DocxApplyOpsOptions,
  materializeParagraph,
  OpFailure,
  type OpDefinition,
  type Step,
} from "./op-core";
import { protectedKindsInTableFrame } from "./protect";
import { inside, visibleRuns, xmlTree, type Tree } from "./revision-xml";
import { paragraphText } from "./text";
import type { JsonSchema } from "./tool";
import type { DocxBlockTarget } from "./types";

const codes = [
  "PAGE",
  "NUMPAGES",
  "SECTION",
  "SECTIONPAGES",
  "NUMWORDS",
  "NUMCHARS",
  "TOC",
  "REF",
  "PAGEREF",
  "NOTEREF",
  "STYLEREF",
  "SEQ",
  "MERGEFIELD",
  "DOCVARIABLE",
  "DATE",
  "TIME",
  "CREATEDATE",
  "SAVEDATE",
  "PRINTDATE",
  "TITLE",
  "AUTHOR",
  "SUBJECT",
  "KEYWORDS",
  "LASTSAVEDBY",
  "REVNUM",
] as const;
const controls = ["text", "richText", "checkbox", "dropdown", "date"] as const;
const positions = ["before", "after", "replace"] as const;
const formats = [
  "Arabic",
  "ROMAN",
  "roman",
  "ALPHABETIC",
  "alphabetic",
  "Ordinal",
  "CardText",
  "OrdText",
] as const;

interface FieldConfig {
  code: (typeof codes)[number];
  name?: string;
  levels?: number;
  format?: (typeof formats)[number];
}
interface Placement extends DocxBlockTarget {
  text?: string;
}
interface Position {
  position?: (typeof positions)[number];
}
interface Target {
  index: number;
}
interface Deletion extends Target {
  keepText?: boolean;
}
export type Op =
  | (Placement & { op: "insertField"; field: FieldConfig & Position })
  | { op: "editField"; block: string; text?: string; field: Target & Partial<FieldConfig> }
  | { op: "deleteField"; block: string; field: Deletion }
  | (DocxBlockTarget & { op: "addBookmark"; field: { name: string } })
  | { op: "deleteBookmark"; block: string; field: Target | { name: string } }
  | (Placement & { op: "insertControl"; field: ControlConfig & Position })
  | { op: "editControl"; block: string; text?: string; field: Target & Partial<ControlConfig> }
  | { op: "deleteControl"; block: string; field: Deletion };

const properties: Record<string, JsonSchema> = {
  field: {
    type: "object",
    properties: {
      index: { type: "integer", description: "1-based item number within this block from fields." },
      position: { type: "string", enum: [...positions] },
      code: { type: "string", enum: [...codes] },
      name: { type: "string", description: "Bookmark, style, sequence, merge field or variable name." },
      levels: { type: "integer", description: "Last heading level included in TOC (1–9, default 3)." },
      format: { type: "string", enum: [...formats] },
      keepText: { type: "boolean", description: "Unlink, retaining the displayed text." },
      kind: { type: "string", enum: [...controls] },
      tag: { type: "string" },
      title: { type: "string" },
      checked: { type: "boolean" },
      options: { type: "array", items: { type: "string" } },
    },
    additionalProperties: false,
  },
};
const placement = ["block", "find", "occurrence", "text", "field"];
const insertHelp = "Append by default. With find, field.position defaults to replace, or use before/after.";
const deletionHelp = "Use field.index from a formatting read. Set field.keepText to unwrap.";
function definition(label: string, help: string, fields = ["block", "field"]): OpDefinition {
  return { fields, help, properties, label };
}

export const definitions: Record<Op["op"], OpDefinition> = {
  insertField: definition(
    "Insert field",
    "Give field.code, field.name for named fields, optional text for the cached result or field.levels for TOC. " +
      insertHelp,
    placement
  ),
  editField: definition(
    "Update field",
    "Use field.index from a formatting read and supply a new field.code (with any settings), text for a cached result or both.",
    ["block", "text", "field"]
  ),
  deleteField: definition("Remove field", deletionHelp),
  addBookmark: definition("Add bookmark", "Give field.name to bookmark find or the whole paragraph.", [
    "block",
    "find",
    "occurrence",
    "field",
  ]),
  deleteBookmark: definition(
    "Remove bookmark",
    "Remove the bookmark by field.name or field.index, keeping the content."
  ),
  insertControl: definition(
    "Insert content control",
    "Set field.kind and optional tag/title. Use field.checked for checkbox, field.options for dropdown, text for the value (date YYYY-MM-DD). " +
      insertHelp,
    placement
  ),
  editControl: definition(
    "Update form or content control",
    "Use field.index from a formatting read plus text or field.checked. Optional field.tag, title or options.",
    ["block", "text", "field"]
  ),
  deleteControl: definition("Remove form or content control", deletionHelp),
};

function string(value: unknown) {
  if (typeof value !== "string" || /[\x00-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]/u.test(value))
    throw invalid("Use valid Word text.");
  return value.replace(/\r\n?/g, "\n");
}
function choice<T extends string>(value: unknown, choices: readonly T[]): T {
  if (typeof value !== "string" || !choices.includes(value as T))
    throw invalid("Choose one of " + choices.join(", ") + ".");
  return value as T;
}
function indexOf(value: unknown) {
  if (typeof value !== "number" || !Number.isSafeInteger(value) || value < 1)
    throw invalid("Use a 1-based field.index from this paragraph.");
  return value;
}
function nameOf(value: unknown) {
  const name = string(value);
  if (!/^[\p{L}_][\p{L}\p{N}_]{0,39}$/u.test(name))
    throw invalid(
      "Use a name of at most 40 letters, digits or underscores, starting with a letter or underscore."
    );
  return name;
}
function config(source: Record<string, unknown>): FieldConfig {
  const code = choice(source.code, codes);
  const result: FieldConfig = { code };
  if (code === "STYLEREF") {
    const style = string(source.name);
    if (!/^[\p{L}\p{N}_][\p{L}\p{N}_. -]{0,254}$/u.test(style))
      throw invalid("Use a style name for STYLEREF.");
    result.name = style;
  } else if (["REF", "PAGEREF", "NOTEREF", "SEQ", "DOCVARIABLE", "MERGEFIELD"].includes(code)) {
    result.name = nameOf(source.name);
  } else if (source.name !== undefined) throw invalid("This field takes no name.");
  if (source.levels !== undefined) {
    const levels = indexOf(source.levels);
    if (code !== "TOC" || levels > 9) throw invalid("Only TOC accepts levels, from 1 to 9.");
    result.levels = levels;
  }
  if (source.format !== undefined) {
    if (
      ![
        "PAGE",
        "NUMPAGES",
        "SECTION",
        "SECTIONPAGES",
        "PAGEREF",
        "NUMWORDS",
        "NUMCHARS",
        "SEQ",
        "REVNUM",
      ].includes(code)
    )
      throw invalid("A number format requires a numeric field.");
    result.format = choice(source.format, formats);
  }
  return result;
}

export function parse(value: Record<string, unknown>): Op {
  const block = blockId(value, "block", true);
  if (!value.field || typeof value.field !== "object" || Array.isArray(value.field))
    throw invalid("Supply a field object.");
  const field = Object.fromEntries(Object.entries(value.field).filter(([, item]) => item != null));
  const op = value.op;
  const insert = op === "insertField" || op === "insertControl";
  const control = op === "editControl" || op === "insertControl";
  const remove = op === "deleteControl" || op === "deleteField";
  const allowed =
    op === "addBookmark"
      ? ["name"]
      : op === "deleteBookmark"
      ? ["index", "name"]
      : remove
      ? ["index", "keepText"]
      : [
          insert ? "position" : "index",
          ...(control
            ? ["kind", "title", "tag", "checked", "options"]
            : ["code", "name", "levels", "format"]),
        ];
  for (const key of Object.keys(field))
    if (!allowed.includes(key)) throw invalid("Unexpected field option: " + key);
  for (const key of ["checked", "keepText"])
    if (field[key] !== undefined && typeof field[key] !== "boolean")
      throw invalid("Use a boolean for field." + key + ".");
  if (value.occurrence != null && value.find == null) throw invalid("occurrence requires find.");
  if (value.find != null && !insert && op !== "addBookmark")
    throw invalid("Use field.index to edit an existing field.");
  const target = value.find == null ? { block } : parseQuote({ ...value, find: string(value.find) });
  if (op === "addBookmark") {
    const name = nameOf(field.name);
    if (name.startsWith("_")) throw invalid("A new bookmark name must start with a letter.");
    return { op, ...target, field: { name } };
  }
  if (op === "deleteBookmark") {
    if (field.name !== undefined && field.index !== undefined)
      throw invalid("Choose a bookmark by index or name.");
    return {
      op,
      block,
      field: field.name === undefined ? { index: indexOf(field.index) } : { name: nameOf(field.name) },
    };
  }
  if (remove)
    return {
      op,
      block,
      field: {
        index: indexOf(field.index),
        ...(field.keepText !== undefined && { keepText: field.keepText }),
      },
    };
  const text = value.text == null ? {} : { text: string(value.text) };
  const position = field.position === undefined ? {} : { position: choice(field.position, positions) };
  if (position.position === "replace" && value.find == null)
    throw invalid("Quote text to replace using find.");
  if (op === "insertField") return { op, ...target, ...text, field: { ...config(field), ...position } };
  if (op === "editField") {
    if (
      field.code === undefined &&
      (field.name !== undefined ||
        field.levels !== undefined ||
        field.format !== undefined ||
        value.text == null)
    )
      throw invalid("Supply a field.code with its options or text to update the result.");
    return {
      op,
      block,
      ...text,
      field: { index: indexOf(field.index), ...(field.code === undefined ? {} : config(field)) },
    };
  }
  const settings: Partial<ControlConfig> = {};
  if (field.tag !== undefined) settings.tag = string(field.tag);
  if (field.title !== undefined) settings.title = string(field.title);
  if (field.checked !== undefined) settings.checked = field.checked;
  if (field.options !== undefined) {
    if (!Array.isArray(field.options)) throw invalid("Supply dropdown options as a list.");
    settings.options = field.options.map(string);
  }
  if (op === "insertControl")
    return {
      op,
      ...target,
      ...text,
      field: { ...settings, ...position, kind: choice(field.kind, controls) },
    };
  if (op !== "editControl" || (value.text == null && !Object.keys(settings).length))
    throw invalid("Supply a value or properties to update.");
  if (field.kind !== undefined) settings.kind = choice(field.kind, controls);
  return { op, block, ...text, field: { ...settings, index: indexOf(field.index) } };
}

export interface DocxFieldView {
  index: number;
  kind: "field" | "control" | "bookmark";
  code?: string;
  name?: string;
  result?: string;
  control?: ReturnType<typeof readControl>;
  locked?: boolean;
}
interface Item {
  start: number;
  end: number;
  view: DocxFieldView;
  id?: string;
  resultXml?: string;
}

function unsupported(message = "Cannot change this field without disturbing its surrounding markup."): never {
  throw new OpFailure("unsupported_target", message);
}

function textIn(xml: string) {
  const tree = xmlTree("<w:p>" + xml + "</w:p>");
  return tree.elements
    .map((el) =>
      el.tagName === "w:t"
        ? decodeXmlText(tree.inner(el))
        : el.tagName === "w:tab"
        ? "\t"
        : el.tagName === "w:br" || el.tagName === "w:cr"
        ? "\n"
        : ""
    )
    .join("");
}

/** Pair only direct siblings so an edit cannot enter a drawing or a revision. */
function items(tree: Tree): Item[] {
  const xml = tree.raw(tree.root);
  const list: Item[] = [];
  const children = tree.children(tree.root);
  const ends = new Map<string, Element>();
  for (const child of children)
    if (child.tagName === "w:bookmarkEnd") ends.set(xmlAttribute(child.openTag, "w:id") ?? "", child);
  function field(first: Element, last: Element, code: string, resultXml: string, locked?: boolean) {
    const control = /^FORM(?:TEXT|CHECKBOX|DROPDOWN)\b/i.test(code)
      ? readControl(xml.slice(first.start, last.end))
      : undefined;
    const index = list.length + 1;
    list.push({
      start: first.start,
      end: last.end,
      resultXml,
      view: control
        ? { index, kind: "control", control, result: control.value, locked: control.locked }
        : { index, kind: "field", code, result: textIn(resultXml), ...(locked && { locked }) },
    });
  }
  let depth = 0;
  let begin: Element | undefined;
  let separator: Element | undefined;
  let code = "";
  let locked = false;
  for (const child of children) {
    const index = list.length + 1;
    if (!depth && child.tagName === "w:bookmarkStart") {
      const name = xmlAttribute(child.openTag, "w:name");
      const id = xmlAttribute(child.openTag, "w:id");
      if (!name || name === "_GoBack" || id === undefined) continue;
      const end = ends.get(id);
      list.push({
        start: child.start,
        end: child.end,
        id,
        view: {
          index,
          kind: "bookmark",
          name,
          ...(end && end.start >= child.end && { result: textIn(xml.slice(child.end, end.start)) }),
        },
      });
    } else if (!depth && child.tagName === "w:sdt") {
      const control = readControl(tree.raw(child));
      if (control)
        list.push({
          start: child.start,
          end: child.end,
          view: {
            index,
            kind: "control",
            control,
            result: control.value,
            locked: control.locked,
          },
        });
    } else if (!depth && child.tagName === "w:fldSimple") {
      field(
        child,
        child,
        xmlAttribute(child.openTag, "w:instr")?.trim() ?? "",
        tree.inner(child),
        /^(?:1|true|on)$/i.test(xmlAttribute(child.openTag, "w:fldLock") ?? "")
      );
    } else if (child.tagName === "w:r") {
      for (const part of tree.children(child)) {
        if (part.tagName === "w:instrText" && depth === 1 && !separator)
          code += decodeXmlText(tree.inner(part));
        if (part.tagName !== "w:fldChar") continue;
        const type = xmlAttribute(part.openTag, "w:fldCharType");
        if (type === "begin" && depth++ === 0) {
          begin = child;
          separator = undefined;
          code = "";
          locked = /^(?:1|true|on)$/i.test(xmlAttribute(part.openTag, "w:fldLock") ?? "");
        } else if (type === "separate" && depth === 1) {
          separator = child;
        } else if (type === "end" && depth && --depth === 0 && begin) {
          field(begin, child, code.trim(), separator ? xml.slice(separator.end, child.start) : "", locked);
          begin = undefined;
        }
      }
    }
  }
  return list;
}

export function describeFields(paragraph: ParagraphNode): DocxFieldView[] {
  const xml = currentParagraphXml(paragraph);
  if (!xml) {
    const result: DocxFieldView[] = [];
    for (const child of paragraph.children) {
      const index = result.length + 1;
      if (child.type === "text" && child.fieldInstruction) {
        result.push({ index, kind: "field", code: child.fieldInstruction.trim(), result: child.text });
      } else if (child.type === "form-field" && child.sourceXml) {
        const control = readControl(child.sourceXml);
        if (control)
          result.push({ index, kind: "control", control, result: control.value, locked: control.locked });
      }
    }
    return result;
  }
  if (!/<w:(?:fldChar|fldSimple|sdt|bookmarkStart)\b/.test(xml)) return [];
  try {
    return items(xmlTree(xml.trim())).map(({ view }) => view);
  } catch {
    return [];
  }
}

function nextId(index: DocxBlockIndex) {
  const ids = new Set<number>();
  for (const { node } of index.entries) {
    if (node.type !== "paragraph" || !node.sourceXml?.includes("w:id")) continue;
    for (const el of xmlTree(node.sourceXml).elements) {
      if (el.tagName === "w:id") ids.add(Number(xmlAttribute(el.openTag, "w:val")));
      if (el.tagName === "w:bookmarkStart" || el.tagName === "w:bookmarkEnd")
        ids.add(Number(xmlAttribute(el.openTag, "w:id")));
    }
  }
  let id = 1;
  while (ids.has(id)) id++;
  return id;
}

function bookmark(index: DocxBlockIndex, name: string) {
  for (const { node } of index.entries) {
    if (node.type !== "paragraph" || !node.sourceXml?.includes("w:bookmarkStart")) continue;
    const found = describeFields(node).find(
      (item) => item.kind === "bookmark" && item.name?.toLowerCase() === name.toLowerCase()
    );
    if (found) return found;
  }
}

function instruction(field: FieldConfig, index: DocxBlockIndex) {
  const { code, name, levels, format } = field;
  let value: string = code;
  let result = "";
  if (code === "TOC") {
    const depth = levels ?? 3;
    value += ' \\o "1-' + depth + '" \\h \\z \\u';
    result = index.entries
      .flatMap(({ node, story }) =>
        !story && node.type === "paragraph" && node.style?.headingLevel && node.style.headingLevel <= depth
          ? [paragraphText(node)]
          : []
      )
      .join("\n");
  } else if (code === "REF" || code === "PAGEREF" || code === "NOTEREF") {
    const target = bookmark(index, name!);
    if (!target) throw invalid("Use the name of an existing bookmark.");
    value += " " + target.name + " \\h";
    result = code === "REF" ? target.result ?? "" : "1";
  } else if (code === "STYLEREF") {
    value += ' "' + name + '"';
    const source = index.entries.find(
      ({ node, story }) =>
        !story &&
        node.type === "paragraph" &&
        (node.style?.styleName === name || node.style?.styleId === name)
    )?.node;
    if (source?.type === "paragraph") result = paragraphText(source);
  } else if (name) {
    value += " " + name;
    result = code === "SEQ" ? "1" : "«" + name + "»";
  } else if (["PAGE", "NUMPAGES", "SECTION", "SECTIONPAGES"].includes(code)) {
    result = "1";
  } else if (code === "NUMWORDS" || code === "NUMCHARS") {
    let n = 0;
    for (const { node, story } of index.entries)
      if (!story && node.type === "paragraph") {
        const text = paragraphText(node);
        n += code === "NUMWORDS" ? text.match(/\S+/g)?.length ?? 0 : text.replace(/\s/g, "").length;
      }
    result = String(n);
  }
  if (format) value += " \\* " + format;
  return { value, result };
}

function textRun(text: string, rPr: string) {
  return "<w:r>" + rPr + textXml(text) + "</w:r>";
}

function fieldXml(code: string, cached: string, dirty: boolean) {
  return (
    '<w:r><w:fldChar w:fldCharType="begin"' +
    (dirty ? ' w:dirty="true"' : "") +
    "/></w:r>" +
    '<w:r><w:instrText xml:space="preserve"> ' +
    escapeXmlText(code) +
    " </w:instrText></w:r>" +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    cached +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  );
}

function place(
  tree: Tree,
  text: string,
  range: { start: number; end: number },
  position: Position["position"],
  quoted: boolean,
  make: (selection: string, rPr: string) => string
) {
  const children = tree.children(tree.root);
  const xml = tree.raw(tree.root);
  if (!quoted) {
    const props = children[0]?.tagName === "w:pPr" ? tree.raw(children[0]) : "";
    const body = tree.inner(tree.root);
    const content = props ? body.slice(children[0]!.end - tree.root.openEnd) : body;
    if (position === "before") return inside(tree.root, props + make("", "") + content);
    if (position === "after") return inside(tree.root, body + make("", ""));
    return inside(tree.root, props + make(content, ""));
  }
  const visible = visibleRuns(tree);
  if (visible.text !== text) unsupported("Quote plain text outside fields, or append without find.");
  const runs = visible.runs.filter((run) => run.start < range.end && run.end > range.start);
  if (!runs.length) unsupported();
  const first = runs[0]!;
  const last = runs.at(-1)!;
  if (
    children.indexOf(last.el) - children.indexOf(first.el) + 1 !== runs.length ||
    runs.some(
      (run) =>
        run.el.parentStart !== tree.root.start ||
        run.parts.some((part) => part.el.tagName !== "w:t") ||
        (run.properties && tree.raw(run.properties).includes("<w:rPrChange"))
    ) ||
    items(tree).some((item) => item.end > first.el.start && item.start < last.el.end)
  )
    unsupported("Quote uninterrupted text outside fields, controls and revisions.");
  function slice(run: typeof first, from: number, to: number) {
    if (from >= to) return "";
    if (from === run.start && to === run.end) return tree.raw(run.el);
    const rPr = run.properties ? tree.raw(run.properties) : "";
    return inside(
      run.el,
      rPr + '<w:t xml:space="preserve">' + escapeXmlText(text.slice(from, to)) + "</w:t>"
    );
  }
  const selection = runs
    .map((run) => slice(run, Math.max(range.start, run.start), Math.min(range.end, run.end)))
    .join("");
  const fragment = make(selection, first.properties ? tree.raw(first.properties) : "");
  return (
    xml.slice(0, first.el.start) +
    slice(first, first.start, range.start) +
    (position === "after" ? selection : "") +
    fragment +
    (position === "before" ? selection : "") +
    slice(last, range.end, last.end) +
    xml.slice(last.el.end)
  );
}

function changeField(
  item: Item,
  xml: string,
  op: Extract<Op, { op: "editField" | "deleteField" }>,
  index: DocxBlockIndex
) {
  if (item.view.locked) unsupported("This field is locked.");
  const tree = xmlTree("<w:p>" + xml + "</w:p>");
  const children = tree.children(tree.root);
  const simple = children[0]?.tagName === "w:fldSimple";
  const fields = tree.elements.filter((el) => el.tagName === "w:fldChar");
  const markers = fields.map((el) => xmlAttribute(el.openTag, "w:fldCharType")).join(",");
  if (simple ? fields.length > 0 : markers !== "begin,separate,end" && markers !== "begin,end")
    unsupported("A nested or incomplete field cannot be edited safely.");
  const runs = simple ? tree.children(children[0]!) : children;
  let rPr = "";
  let inResult = simple;
  for (const run of runs) {
    if (run.tagName !== "w:r") unsupported();
    const parts = tree.children(run);
    const properties = parts.find((el) => el.tagName === "w:rPr");
    if (properties && tree.raw(properties).includes("<w:rPrChange")) unsupported();
    const marker = parts.find((el) => el.tagName === "w:fldChar");
    if (marker) {
      if (parts.some((el) => el !== marker && el !== properties) || tree.children(marker).length)
        unsupported();
      inResult = xmlAttribute(marker.openTag, "w:fldCharType") === "separate";
    } else {
      if (
        parts.some(
          (el) =>
            el !== properties &&
            (inResult
              ? !(
                  ["w:t", "w:tab", "w:cr"].includes(el.tagName) ||
                  (el.tagName === "w:br" && !xmlAttribute(el.openTag, "w:type"))
                )
              : el.tagName !== "w:instrText")
        )
      )
        unsupported();
      if (inResult && properties && !rPr) rPr = tree.raw(properties);
    }
  }
  if (op.op === "deleteField") return op.field.keepText ? item.resultXml! : "";
  const next = op.field.code ? instruction({ ...op.field, code: op.field.code }, index) : undefined;
  const code = next?.value ?? item.view.code!;
  if (!next && !codes.includes(code.split(/\s+/)[0]!.toUpperCase() as FieldConfig["code"]))
    unsupported("Updating this field instruction is unsupported.");
  return fieldXml(code, textRun(op.text ?? next?.result ?? "", rPr), op.text === undefined);
}

function change(
  tree: Tree,
  op: Op,
  index: DocxBlockIndex,
  text: string,
  range: { start: number; end: number }
) {
  const xml = tree.raw(tree.root);
  if (op.op === "addBookmark") {
    const { name } = op.field;
    if (bookmark(index, name)) throw invalid("This bookmark name is already in use.");
    const id = nextId(index);
    return place(
      tree,
      text,
      range,
      undefined,
      !!op.find,
      (selection) =>
        '<w:bookmarkStart w:id="' +
        id +
        '" w:name="' +
        name +
        '"/>' +
        selection +
        '<w:bookmarkEnd w:id="' +
        id +
        '"/>'
    );
  }
  if (op.op === "insertField" || op.op === "insertControl") {
    const position = op.field.position ?? (op.find ? "replace" : "after");
    const field = op.op === "insertField" ? instruction(op.field, index) : undefined;
    return place(tree, text, range, position, !!op.find, (selection, rPr) => {
      if (op.op === "insertControl") {
        const value =
          op.text ??
          (position === "replace" && ["text", "richText"].includes(op.field.kind)
            ? text.slice(range.start, range.end)
            : undefined);
        const control = insertControl(op.field, value, nextId(index), rPr);
        if (op.field.kind !== "richText" || op.text !== undefined || position !== "replace") return control;
        const content = xmlTree(control).elements.find((el) => el.tagName === "w:sdtContent")!;
        return control.slice(0, content.openEnd) + selection + control.slice(content.closeStart);
      }
      return fieldXml(field!.value, textRun(op.text ?? field!.result, rPr), op.text === undefined);
    });
  }
  const target = op.field;
  const found = items(tree).find(({ view }) =>
    "index" in target ? view.index === target.index : view.kind === "bookmark" && view.name === target.name
  );
  if (!found) unsupported("No matching item in this paragraph. Read fields again.");
  const original = xml.slice(found.start, found.end);
  let result: string;
  if (op.op === "deleteBookmark") {
    if (found.view.kind !== "bookmark") unsupported("The selected item is not a bookmark.");
    const ends = tree
      .children(tree.root)
      .filter((el) => el.tagName === "w:bookmarkEnd" && xmlAttribute(el.openTag, "w:id") === found.id);
    if (!ends.length && found.id !== undefined) {
      const first = index.entries.indexOf(requireParagraph(index, op.block));
      for (const entry of index.entries.slice(first + 1)) {
        if (entry.node.type !== "paragraph") continue;
        const next = currentParagraphXml(entry.node);
        if (!next?.includes("w:bookmarkEnd")) continue;
        const other = xmlTree(next);
        const end = other
          .children(other.root)
          .find((el) => el.tagName === "w:bookmarkEnd" && xmlAttribute(el.openTag, "w:id") === found.id);
        if (end)
          return {
            xml: xml.slice(0, found.start) + xml.slice(found.end),
            endBlock: entry.id,
            endXml: next.slice(0, end.start) + next.slice(end.end),
          };
      }
    }
    if (ends.length !== 1 || ends[0]!.start < found.end)
      unsupported("Cannot identify the end of this bookmark.");
    return xml.slice(0, found.start) + xml.slice(found.end, ends[0]!.start) + xml.slice(ends[0]!.end);
  }
  if (op.op === "editField" || op.op === "deleteField") {
    if (found.view.kind !== "field") unsupported("The selected item is not a field.");
    result = changeField(found, original, op, index);
  } else {
    if (found.view.kind !== "control") unsupported("The selected item is not a form or content control.");
    result =
      op.op === "editControl"
        ? editControl(original, op.field, op.text)
        : removeControl(original, op.field.keepText ?? false);
  }
  return xml.slice(0, found.start) + result + xml.slice(found.end);
}

const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const namespaces =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="' +
  office +
  '"';

/** Reimport one paragraph so dynamic fields, controls and bookmark offsets match a reopen. */
function refresh(
  model: DocModel,
  source: ParagraphNode,
  xml: string,
  options: DocxApplyOpsOptions
): ParagraphNode {
  const story = editingStory(model);
  const dynamic = story === "header" || story === "footer";
  const pkg = createMinimalDocxPackage(
    "<w:document " +
      namespaces +
      "><w:body>" +
      (dynamic ? '<w:p/><w:sectPr><w:headerReference w:type="default" r:id="live"/></w:sectPr>' : xml) +
      "</w:body></w:document>"
  );
  for (const [key, part] of options.basePackage?.parts ?? []) {
    if (/^word\/(?:styles|numbering|settings|theme\/theme1|_rels\/document\.xml\.rels)\b/.test(key))
      pkg.parts.set(key, part);
  }
  if (dynamic) {
    const name = "word/header1.xml";
    pkg.parts.set(name, { name, content: "<w:hdr " + namespaces + ">" + xml + "</w:hdr>" });
    const rels = "word/_rels/document.xml.rels";
    pkg.parts.set(rels, {
      name: rels,
      content:
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="live" Target="header1.xml" Type="' +
        office +
        '/header"/></Relationships>',
    });
  }
  const parsed = normalizeDocModel(wasmBuildDocModelFromPackageSync(mapsToWasmPackage(pkg)) as DocModel);
  const next = dynamic ? parsed.metadata.headerSections[0]?.nodes[0] : parsed.nodes[0];
  if (next?.type !== "paragraph") unsupported();
  const images = source.children.filter((child) => child.type === "image");
  let image = 0;
  const children = next.children.map((child) => {
    if (child.type === "image") return images[image++] ?? unsupported();
    return child;
  });
  if (image !== images.length) unsupported();
  const links = (p: ParagraphNode) =>
    p.children.flatMap((child) =>
      child.type === "text" && child.link && !child.link.startsWith("#") ? [child.link] : []
    );
  if (links(source).join("\0") !== links(next).join("\0")) unsupported();
  return {
    ...source,
    children,
    sourceXml: xml,
    sourceTextPatch: undefined,
    sourceRunProvenance: provenanceOf(children.filter((child) => child.type === "text")),
    bookmarks: next.bookmarks,
  };
}

export function apply(model: DocModel, op: Op, options: DocxApplyOpsOptions): Step {
  const { index, entry, text, located } = quoteTarget(model, op);
  const source = entry.node;
  const original = (currentParagraphXml(source) ?? materializeParagraph(model, source)).trim();
  const patches: { entry: typeof entry; paragraph: ParagraphNode }[] = [];
  try {
    const tree = xmlTree(original);
    if (tree.root.tagName !== "w:p" || tree.raw(tree.root) !== original) unsupported();
    const document = editingDocument(model);
    const scope =
      op.op === "addBookmark" || op.op === "insertControl" || op.op === "insertField" || op.op === "editField"
        ? indexDocxBlocks(document, "all")
        : index;
    const changeSet = change(tree, op, scope, text, located);
    const xml = typeof changeSet === "string" ? changeSet : changeSet.xml;
    if (xml === original) return unchanged(op.op, model);
    patches.push({ entry, paragraph: refresh(model, source, xml, options) });
    if (typeof changeSet !== "string") {
      const last = requireParagraph(index, changeSet.endBlock);
      patches.push({
        entry: last,
        paragraph: { ...last.node, sourceXml: changeSet.endXml, sourceTextPatch: undefined },
      });
    }
  } catch (error) {
    if (error instanceof OpFailure) throw error;
    unsupported();
  }
  const rewritten: string[] = [];
  for (const { entry, paragraph } of patches) {
    if (entry.cellPath) {
      const { rowIndex, cellIndex } = entry.cellPath;
      const next = replaceTableCellParagraph(
        model,
        entry.bodyIndex,
        rowIndex,
        cellIndex,
        entry.node,
        paragraph,
        {
          matchByPosition: true,
          onDiscardSource(table) {
            const lost = protectedKindsInTableFrame(table);
            if (table.reviewRows?.length) lost.push("trackedChange");
            refuseLoss(lost, options, index, entry);
            if (table.sourceXml && table.blockId) rewritten.push(table.blockId);
          },
        }
      );
      if (next === model) unsupported();
      model = next;
    } else {
      const nodes = model.nodes.slice();
      nodes[entry.bodyIndex] = paragraph;
      model = { ...model, nodes };
    }
  }
  return {
    model,
    result: { op: op.op, changed: patches.map(({ entry }) => entry.id), created: [], removed: [] },
    rewritten,
  };
}
