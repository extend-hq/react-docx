import {
  setXmlAttribute,
  xmlAttribute,
  type DocModel,
  type DocumentSection,
  type ParagraphNode,
} from "@extend-ai/react-docx-doc-model";
import { currentParagraphXml } from "@extend-ai/react-docx-editor-ops";
import { indexDocxBlocks, shortDocxBlockId } from "./blocks";
import { editInlineBreak } from "./inline-break";
import {
  allocateIds, blockId, invalid, materializeParagraph, OpFailure, refuseLoss, requireBlock, unchanged,
  type DocxApplyOpsOptions, type OpDefinition, type Step,
} from "./op-core";
import { inside, visibleRuns, xmlTree } from "./revision-xml";
import { paragraphText } from "./text";

export function getSections(model: DocModel): DocumentSection[] {
  const { sections, sectionPropertiesXml, headerSections, footerSections } = model.metadata;
  return sections?.length
    ? sections
    : [{ startNodeIndex: 0, sectionPropertiesXml, headerSections, footerSections }];
}

function changeParagraphSection(model: DocModel, p: ParagraphNode, next?: string): ParagraphNode {
  const xml = currentParagraphXml(p) ?? materializeParagraph(model, p);
  const unsupported = () => new OpFailure("unsupported_target",
    "Cannot locate the paragraph's section boundary.", { block: p.blockId });
  let tree;
  try {
    tree = xmlTree(xml);
  } catch {
    throw unsupported();
  }
  const props = tree.children(tree.root).find(el => el.tagName === "w:pPr");
  const children = props ? tree.children(props) : [];
  const old = children.find(el => el.tagName === "w:sectPr");
  if (tree.root.tagName !== "w:p" || tree.raw(tree.root) !== xml.trim()) throw unsupported();
  if (!next && !old) return p;
  let sourceXml: string;
  if (old) {
    sourceXml = xml.slice(0, old.start) + (next ?? "") + xml.slice(old.end);
  } else if (props && !props.selfClosing) {
    const insert = children.find(el => el.tagName === "w:pPrChange")?.start ?? props.closeStart;
    sourceXml = xml.slice(0, insert) + next + xml.slice(insert);
  } else {
    const replacement = props ? inside(props, next!) : "<w:pPr>" + next + "</w:pPr>";
    sourceXml = props
      ? xml.slice(0, props.start) + replacement + xml.slice(props.end)
      : inside(tree.root, replacement + tree.inner(tree.root));
  }
  return { ...p, sourceXml, sourceTextPatch: undefined };
}

function boundaries(sections: DocumentSection[]) {
  const result = new Map<number, string>();
  for (let i = 1; i < sections.length; i++) {
    result.set(sections[i]!.startNodeIndex - 1, sections[i - 1]!.sectionPropertiesXml ?? "<w:sectPr/>");
  }
  return result;
}

/** Intermediate sections close in paragraph properties. The final section closes in the body. */
export function withSections(model: DocModel, sections: DocumentSection[]): DocModel {
  const before = boundaries(getSections(model));
  const after = boundaries(sections);
  let nodes = model.nodes;
  for (const at of new Set([...before.keys(), ...after.keys()])) {
    if (before.get(at) === after.get(at)) continue;
    const node = nodes[at];
    if (node?.type !== "paragraph") {
      throw new OpFailure("unsupported_target", "A section must end at a body paragraph.", { block: node?.blockId });
    }
    if (nodes === model.nodes) nodes = model.nodes.slice();
    nodes[at] = changeParagraphSection(model, node, after.get(at));
  }
  const stories = (key: "headerSections" | "footerSections") =>
    [...new Map(sections.flatMap(s => s[key]).map(story => [story.partName, story])).values()];
  return {
    ...model, nodes,
    metadata: {
      ...model.metadata, sections,
      sectionPropertiesXml: sections.at(-1)?.sectionPropertiesXml,
      headerSections: stories("headerSections"),
      footerSections: stories("footerSections"),
    },
  };
}

const paperSizes = {
  letter: [12240, 15840],
  legal: [12240, 20160],
  tabloid: [15840, 24480],
  a3: [16838, 23811],
  a4: [11906, 16838],
  a5: [8391, 11906],
} as const;

const choice = <T extends string>(...values: T[]) => ({ type: "string" as const, enum: values });
const points = { type: "number" as const };
const integer = { type: "integer" as const };
const flag = { type: "boolean" as const };
const marginKeys = {
  marginTopPt: "top",
  marginBottomPt: "bottom",
  marginLeftPt: "left",
  marginRightPt: "right",
  headerDistancePt: "header",
  footerDistancePt: "footer",
  gutterPt: "gutter",
} as const;
const setup = {
  paperSize: choice(...Object.keys(paperSizes) as (keyof typeof paperSizes)[]),
  widthPt: points,
  heightPt: points,
  orientation: choice("portrait", "landscape"),
  ...Object.fromEntries(Object.keys(marginKeys).map(key => [key, points])) as Record<keyof typeof marginKeys, typeof points>,
  columns: integer,
  columnWidthsPt: {
    type: "array" as const, items: points,
    description: "Unequal column widths. Without an explicit gap, remaining width goes between columns.",
  },
  columnGapPt: points,
  columnSeparator: flag,
  pageNumberStart: integer,
  continuePageNumbering: flag,
  pageNumberFormat: choice("decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter", "none"),
  verticalAlignment: choice("top", "center", "both", "bottom"),
  sectionStart: choice("nextPage", "continuous", "evenPage", "oddPage", "nextColumn"),
};
const settings = {
  ...setup,
  allSections: flag,
  breakType: choice("line", "page", "column", "section"),
  offset: integer,
};
type Property<T> = T extends { enum: (infer U)[] } ? U : T extends { type: "boolean" } ? boolean
  : T extends { type: "array" } ? number[] : number;
type PageSetup = { [K in keyof typeof setup]?: Property<typeof setup[K]> };
type InlineBreak = { breakType: "line" | "page" | "column"; offset?: number };
export type Op =
  | { op: "setPageSetup"; block: string; pageSetup: PageSetup & { allSections?: boolean } }
  | { op: "insertBreak"; block: string; pageSetup: InlineBreak | ({ breakType: "section" } & PageSetup); ids?: string[] }
  | { op: "removeBreak"; block: string; pageSetup: InlineBreak | { breakType: "section" } };

const properties = { pageSetup: { type: "object", properties: settings, additionalProperties: false } };
export const definitions: Record<Op["op"], OpDefinition> = {
  setPageSetup: {
    fields: ["block", "pageSetup"], properties, label: "Change page setup",
    help: "Set pageSetup on the block's section or allSections:true. Use points (72 per inch), paperSize or custom dimensions, margins, columns, sectionStart, pageNumberStart or continuePageNumbering:true. Numbering applies to PAGE fields.",
  },
  insertBreak: {
    fields: ["block", "pageSetup"], properties, label: "Insert break", tracking: "native",
    help: "Set pageSetup.breakType to line, page or column at UTF-16 offset (default end), or section after the body paragraph with optional settings for the new section (default nextPage). Section breaks require direct application or proposal approval.",
  },
  removeBreak: {
    fields: ["block", "pageSetup"], properties, label: "Remove break", tracking: "native",
    help: "Remove pageSetup.breakType in the paragraph. Supply offset if repeated. A section break follows the named body paragraph and merging keeps the following section's layout. Section breaks require direct application or proposal approval.",
  },
};

export function parse(value: Record<string, unknown>): Op {
  const { op, pageSetup, ids } = value;
  const block = blockId(value, "block", true);
  if (!pageSetup || typeof pageSetup !== "object" || Array.isArray(pageSetup)) {
    throw invalid("Supply pageSetup.");
  }
  const input = Object.fromEntries(Object.entries(pageSetup).filter(([, value]) => value != null));
  const section = input.breakType === "section";
  const isSetup = op === "setPageSetup";
  if (!isSetup && !Object.hasOwn(input, "breakType")) throw invalid("Supply pageSetup.breakType.");
  const acceptsLayout = isSetup || (section && op === "insertBreak");
  const keys = Object.keys(input);
  if (isSetup && !keys.some(k => Object.hasOwn(setup, k))) throw invalid("Supply at least one page setting.");
  for (const key of keys) {
    const allowed = (acceptsLayout && Object.hasOwn(setup, key)) ||
      (isSetup ? key === "allSections" : key === "breakType" || (!section && key === "offset"));
    if (!allowed) throw invalid("Unexpected pageSetup property " + key + ".");
    const spec = settings[key as keyof typeof settings];
    const v = input[key];
    let valid: boolean;
    if (spec.type === "string") valid = typeof v === "string" && (spec.enum as string[]).includes(v);
    else if (spec.type === "boolean") valid = typeof v === "boolean";
    else if (spec.type === "array") {
      valid = Array.isArray(v) && v.length >= 2 && v.length <= 45 &&
        [...v].every(w => typeof w === "number" && w >= 0.05 && w <= 1584) &&
        (input.columns === undefined || input.columns === v.length);
      if (valid) input[key] = [...v];
    } else if (spec.type === "integer") {
      const max = key === "columns" ? 45 : key === "pageNumberStart" ? 32767 : Number.MAX_SAFE_INTEGER;
      valid = typeof v === "number" && Number.isInteger(v) && v >= (key === "columns" ? 1 : 0) && v <= max;
    } else {
      const min = key === "widthPt" || key === "heightPt" ? 0.05 : 0;
      valid = typeof v === "number" && v >= min && v <= 1584;
    }
    if (!valid) throw invalid("Invalid pageSetup property " + key + ".");
  }
  if (input.paperSize && (input.widthPt || input.heightPt)) throw invalid("Choose paperSize or custom dimensions.");
  if (input.continuePageNumbering !== undefined &&
      (input.continuePageNumbering !== true || input.pageNumberStart !== undefined)) {
    throw invalid("Choose pageNumberStart or continuePageNumbering:true.");
  }
  if (ids != null && (op !== "insertBreak" || !section || !Array.isArray(ids) ||
      ids.length !== 1 || typeof ids[0] !== "string" || !ids[0])) throw invalid("Invalid section insertion ids.");
  return { op, block, pageSetup: input, ...(ids ? { ids } : {}) } as Op;
}

const order = (
  "headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders " +
  "lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter " +
  "docGrid printerSettings sectPrChange"
).split(" ").map(name => "w:" + name);
const marginDefaults: Record<string, number> = {
  top: 1440, bottom: 1440, left: 1440, right: 1440, header: 720, footer: 720, gutter: 0,
};
const twips = (points: number) => Math.round(points * 20);

function sectionProperties(xml?: string) {
  let tree;
  try {
    tree = xmlTree(xml || "<w:sectPr/>");
  } catch {
    throw new OpFailure("unsupported_target", "Malformed section properties.");
  }
  const root = tree.root;
  if (root.tagName !== "w:sectPr") throw new OpFailure("unsupported_target", "Invalid section properties.");
  const children = tree.children(root);
  const find = (key: string) => children.find(el => el.tagName === "w:" + key);
  const read = (key: string, name: string) => xmlAttribute(find(key)?.openTag ?? "", "w:" + name);
  const number = (key: string, name: string, fallback: number) => {
    const value = Number(read(key, name));
    return Number.isFinite(value) ? value : fallback;
  };
  return { tree, root, children, find, read, number };
}

/** Edit direct children only, retaining historical properties and unrelated markup. */
function configure(xml: string | undefined, patch: PageSetup, split = false): string {
  const { tree, root, children, find, read, number } = sectionProperties(xml);
  const updates = new Map<string, string>();
  function write(name: string, attrs: Record<string, string | number | undefined>, columns?: string) {
    const child = find(name);
    let open = child?.openTag ?? "<w:" + name + "/>";
    for (const [key, value] of Object.entries(attrs)) {
      open = setXmlAttribute(open, "w:" + key, value === undefined ? undefined : String(value));
    }
    let tail = child ? tree.raw(child).slice(child.openTag.length) : "";
    if (columns !== undefined) {
      if (child) {
        for (const col of tree.children(child).reverse().filter(el => el.tagName === "w:col")) {
          tail = tail.slice(0, col.start - child.openEnd) + tail.slice(col.end - child.openEnd);
        }
      }
      if (columns) {
        if (!child || child.selfClosing) {
          open = open.replace(/\s*\/>$/, ">");
          tail = "</w:cols>";
        }
        tail = columns + tail;
      }
    }
    updates.set("w:" + name, open + tail);
  }

  const paper = patch.paperSize && paperSizes[patch.paperSize];
  let width = patch.widthPt ? twips(patch.widthPt) : paper?.[0] ?? number("pgSz", "w", 12240);
  let height = patch.heightPt ? twips(patch.heightPt) : paper?.[1] ?? number("pgSz", "h", 15840);
  const resize = !!(paper || patch.widthPt || patch.heightPt || patch.orientation);
  if (resize) {
    const custom = patch.widthPt || patch.heightPt;
    const landscape = read("pgSz", "orient") === "landscape" ||
      (!read("pgSz", "orient") && number("pgSz", "w", 12240) > number("pgSz", "h", 15840));
    const orientation = patch.orientation ?? ((custom ? width > height : landscape) ? "landscape" : "portrait");
    if ((orientation === "landscape") !== (width > height)) [width, height] = [height, width];
    write("pgSz", { w: width, h: height, orient: orientation, code: undefined });
  }

  const margins: Record<string, number> = {};
  let marginsChanged = false;
  for (const key of Object.keys(marginKeys) as (keyof typeof marginKeys)[]) {
    const attr = marginKeys[key];
    const value = patch[key];
    if (value !== undefined) marginsChanged = true;
    margins[attr] = value === undefined ? number("pgMar", attr, marginDefaults[attr]!) : twips(value);
  }
  if (marginsChanged) write("pgMar", margins);

  const widths = patch.columnWidthsPt?.map(twips);
  const count = widths?.length ?? patch.columns ?? number("cols", "num", 1);
  const available = width - margins.left! - margins.right! - margins.gutter!;
  const gaps = widths && available - widths.reduce((sum, w) => sum + w, 0);
  const gap = patch.columnGapPt !== undefined ? twips(patch.columnGapPt)
    : gaps !== undefined ? Math.floor(gaps / (count - 1)) : number("cols", "space", 720);
  const reset = widths !== undefined || patch.columns !== undefined || patch.columnGapPt !== undefined;
  if (resize || marginsChanged || reset) {
    if (height <= Math.abs(margins.top!) + Math.abs(margins.bottom!) ||
        available <= gap * (count - 1)) {
      throw invalid("The page has no room for text after margins and column gaps.");
    }
    if (gaps !== undefined && (gaps < 0 || (patch.columnGapPt !== undefined && gap * (count - 1) !== gaps))) {
      throw invalid("Column widths and gaps must fill the text area. Omit columnGapPt to calculate the gaps.");
    }
  }
  if (reset || patch.columnSeparator !== undefined) {
    const custom = widths?.map((w, i) => {
      const space = gap + (i < gaps! % (count - 1) ? 1 : 0);
      return '<w:col w:w="' + w + '"' + (i < count - 1 ? ' w:space="' + space + '"' : "") + '/>';
    }).join("");
    write("cols", {
      ...(reset ? { num: count, space: widths ? undefined : gap, equalWidth: widths ? 0 : 1 } : {}),
      ...(patch.columnSeparator !== undefined ? { sep: +patch.columnSeparator } : {}),
    }, reset ? custom ?? "" : undefined);
  }
  const start = patch.sectionStart ?? (split ? "nextPage" : undefined);
  if (start) write("type", { val: start });
  if (patch.verticalAlignment) write("vAlign", { val: patch.verticalAlignment });
  if (patch.pageNumberStart !== undefined || patch.pageNumberFormat ||
      ((patch.continuePageNumbering || split) && read("pgNumType", "start") !== undefined)) {
    write("pgNumType", {
      ...(patch.pageNumberFormat ? { fmt: patch.pageNumberFormat } : {}),
      ...(patch.pageNumberStart !== undefined || patch.continuePageNumbering || split ? { start: patch.pageNumberStart } : {}),
    });
  }

  const additions = order.filter(tag => updates.has(tag) && !children.some(el => el.tagName === tag));
  let body = "";
  let cursor = root.openEnd;
  for (const child of children) {
    body += tree.raw(root).slice(cursor - root.start, child.start - root.start);
    while (additions.length && order.indexOf(additions[0]!) < order.indexOf(child.tagName)) {
      body += updates.get(additions.shift()!);
    }
    if (!split || !["w:headerReference", "w:footerReference", "w:sectPrChange"].includes(child.tagName)) {
      body += updates.get(child.tagName) ?? tree.raw(child);
    }
    cursor = child.end;
  }
  for (const tag of additions) body += updates.get(tag);
  body += tree.raw(root).slice(cursor - root.start, root.closeStart - root.start);
  return inside(root, body);
}

function mergeSections(before: DocumentSection, after: DocumentSection): DocumentSection {
  const from = sectionProperties(before.sectionPropertiesXml).tree;
  const to = sectionProperties(after.sectionPropertiesXml).tree;
  const references: string[] = [];
  const inherit = (kind: "header" | "footer") => {
    const key = kind === "header" ? "headerSections" : "footerSections";
    const tag = "w:" + kind + "Reference";
    const variants = new Set(to.children(to.root).filter(el => el.tagName === tag)
      .map(el => xmlAttribute(el.openTag, "w:type") ?? "default"));
    const inherited = new Set<string>();
    for (const el of from.children(from.root)) {
      if (el.tagName !== tag) continue;
      const variant = xmlAttribute(el.openTag, "w:type") ?? "default";
      if (variants.has(variant)) continue;
      inherited.add(variant);
      references.push(from.raw(el));
    }
    return [...after[key], ...before[key].filter(story => inherited.has(story.referenceType ?? "default"))];
  };
  const headerSections = inherit("header");
  const footerSections = inherit("footer");
  const xml = references.length
    ? inside(to.root, references.join("") + to.inner(to.root))
    : after.sectionPropertiesXml;
  const type = from.children(from.root).find(el => el.tagName === "w:type");
  const sectionStart = (type && xmlAttribute(type.openTag, "w:val")) || "nextPage";
  if (!(setup.sectionStart.enum as string[]).includes(sectionStart)) {
    throw new OpFailure("unsupported_target", "Unsupported section start.");
  }
  return {
    startNodeIndex: before.startNodeIndex, headerSections, footerSections,
    sectionPropertiesXml: configure(xml, { sectionStart: sectionStart as PageSetup["sectionStart"] }),
  };
}

export function apply(model: DocModel, op: Op, options: DocxApplyOpsOptions): Step {
  const index = indexDocxBlocks(model);
  const entry = requireBlock(index, op.block);
  const { node, bodyIndex, id } = entry;
  const result = { op: op.op, changed: [id], created: [] as string[], removed: [] as string[] };
  if (op.op !== "setPageSetup") {
    if (entry.depth || node.type !== "paragraph") {
      throw new OpFailure("unsupported_target", "Choose a body paragraph for a break.", { block: id });
    }
    if (op.pageSetup.breakType !== "section") {
      const nodes = model.nodes.slice();
      const p = node.sourceXml ? node : { ...node, sourceXml: materializeParagraph(model, node) };
      nodes[bodyIndex] = editInlineBreak(p, op.op === "insertBreak" ? "insert" : "remove",
        op.pageSetup.breakType, op.pageSetup.offset);
      return { model: { ...model, nodes }, result };
    }
  }
  const sections = getSections(model).slice();
  let at = 0;
  while (sections[at + 1] && sections[at + 1]!.startNodeIndex <= bodyIndex) at++;
  const current = sections[at]!;
  const changed = new Set<string>();
  let bodyEdit: Step["bodyEdit"];
  if (op.op === "setPageSetup") {
    for (const [i, section] of sections.entries()) {
      if (i !== at && !op.pageSetup.allSections) continue;
      const sectionPropertiesXml = configure(section.sectionPropertiesXml, op.pageSetup);
      if (sectionPropertiesXml === section.sectionPropertiesXml) continue;
      const firstId = model.nodes[section.startNodeIndex]?.blockId;
      if (firstId) changed.add(firstId);
      sections[i] = { ...section, sectionPropertiesXml };
    }
    if (sections.every((s, i) => s === model.metadata.sections?.[i])) {
      return unchanged(op.op, model);
    }
  } else if (op.op === "insertBreak" && op.pageSetup.breakType === "section") {
    const startNodeIndex = bodyIndex + 1;
    if (sections[at + 1]?.startNodeIndex === startNodeIndex) {
      throw invalid("There is already a section break here. Edit the following section with setPageSetup.");
    }
    if (startNodeIndex === model.nodes.length) {
      result.created = allocateIds(index, 1, op.ids);
      bodyEdit = { index: startNodeIndex, inserted: 1, removed: 0 };
      const paragraph: ParagraphNode = {
        type: "paragraph", blockId: result.created[0], children: [{ type: "text", text: "" }],
      };
      model = { ...model, nodes: [...model.nodes, paragraph] };
    } else if (op.ids) throw invalid("This break creates no new paragraph.");
    sections.splice(at + 1, 0, {
      startNodeIndex, headerSections: [], footerSections: [],
      sectionPropertiesXml: configure(current.sectionPropertiesXml, op.pageSetup, true),
    });
  } else {
    const following = sections[at + 1];
    if (following?.startNodeIndex !== bodyIndex + 1) throw invalid("No section break follows that paragraph.");
    if (current.sectionPropertiesXml?.includes("<w:sectPrChange")) refuseLoss(["trackedChange"], options, index, entry);
    sections.splice(at, 2, mergeSections(current, following));
  }
  const next = withSections(model, sections);
  changed.add(id);
  if (model.nodes !== next.nodes) {
    next.nodes.forEach((n, i) => {
      if (n !== model.nodes[i] && n.blockId) changed.add(n.blockId);
    });
  }
  return { model: next, result: { ...result, changed: [...changed] }, bodyEdit };
}

export function describeLayout(section: DocumentSection) {
  const { read, number, find, tree } = sectionProperties(section.sectionPropertiesXml);
  const widthPt = number("pgSz", "w", 12240) / 20;
  const heightPt = number("pgSz", "h", 15840) / 20;
  const columns = find("cols");
  const custom = columns && tree.children(columns).filter(el => el.tagName === "w:col");
  return {
    widthPt, heightPt,
    orientation: read("pgSz", "orient") ?? (widthPt > heightPt ? "landscape" : "portrait"),
    ...Object.fromEntries(Object.entries(marginKeys)
      .map(([key, attr]) => [key, number("pgMar", attr, marginDefaults[attr]!) / 20])),
    sectionStart: read("type", "val") ?? "nextPage",
    verticalAlignment: read("vAlign", "val") ?? "top",
    pageNumberFormat: read("pgNumType", "fmt") ?? "decimal",
    ...(read("pgNumType", "start") !== undefined
      ? { pageNumberStart: number("pgNumType", "start", 1) } : { continuePageNumbering: true }),
    ...(custom?.length ? {
      columns: custom.length,
      columnWidthsPt: custom.map(col => Number(xmlAttribute(col.openTag, "w:w")) / 20),
      columnGapPt: Number(xmlAttribute(custom[0]!.openTag, "w:space") ?? 0) / 20,
    } : { columns: number("cols", "num", 1), columnGapPt: number("cols", "space", 720) / 20 }),
    columnSeparator: ["true", "1", "on"].includes(read("cols", "sep") ?? ""),
  };
}

export function* layoutEntries(model: DocModel) {
  const index = indexDocxBlocks(model);
  const sections = getSections(model);
  const blockId = (at: number) => shortDocxBlockId(index, model.nodes[at]?.blockId ?? "");
  for (const [i, section] of sections.entries()) {
    const end = sections[i + 1]?.startNodeIndex ?? model.nodes.length;
    yield {
      section: i + 1, block: blockId(section.startNodeIndex), lastBlock: blockId(end - 1),
      pageSetup: describeLayout(section),
    };
    for (let at = section.startNodeIndex; at < end; at++) {
      const paragraph = model.nodes[at];
      if (paragraph?.type !== "paragraph") continue;
      const text = paragraphText(paragraph);
      if (!text.includes("\n")) continue;
      const block = blockId(at);
      const xml = currentParagraphXml(paragraph);
      if (!xml) {
        if (!paragraph.sourceXml) {
          for (const match of text.matchAll(/\n/g)) {
            yield { block, pageSetup: { breakType: "line", offset: match.index } };
          }
        }
        continue;
      }
      const visible = visibleRuns(xmlTree(xml));
      if (visible.text !== text) continue;
      for (const run of visible.runs) {
        let offset = run.start;
        for (const { el, text } of run.parts) {
          if (el.tagName === "w:br" || el.tagName === "w:cr") {
            const type = xmlAttribute(el.openTag, "w:type");
            const breakType = type === "page" || type === "column" ? type : "line";
            yield { block, pageSetup: { breakType, offset } };
          }
          offset += text.length;
        }
      }
    }
  }
}
