import type {
  DocModel,
  ParagraphNode,
  ParagraphStyle,
  ParagraphStyleDefinition,
  ParagraphTabStop,
  TextStyle,
} from "@extend-ai/react-docx-doc-model";
import {
  currentParagraphXml, provenanceOf, replaceTableCellParagraph,
} from "@extend-ai/react-docx-editor-ops";
import { indexDocxBlocks } from "./blocks";
import {
  blockId, invalid, isRecord, OpFailure, refuseLoss, requireParagraph, unchanged,
  type DocxApplyOpsOptions, type OpDefinition, type Step,
} from "./op-core";
import { protectedKindsInTableFrame } from "./protect";
import { xmlTree } from "./revision-xml";
import { properties, replaceProperties, type PropertyChanges } from "./source-format";
import type { JsonSchema } from "./tool";

const edges = ["top", "left", "bottom", "right", "between", "bar"] as const;
const borderTypes = [
  "none", "nil", "single", "double", "thick", "dotted", "dashed", "dotDash",
  "dotDotDash", "triple", "wave", "doubleWave", "dashSmallGap", "dashDotStroked",
] as const;
const alignments = ["left", "center", "right", "decimal", "bar", "clear"] as const;
const leaders = ["none", "dot", "hyphen", "underscore", "middleDot"] as const;
type Tab = ParagraphTabStop & { positionTwips: number };
type Border = {
  type: typeof borderTypes[number];
  color?: string;
  sizeEighthPt?: number;
  spacePt?: number;
  frame?: boolean;
  shadow?: boolean;
};
interface ParagraphSettings {
  styleId?: string;
  tabStops?: Tab[];
  borders?: Partial<Record<typeof edges[number], Border>>;
}
export type Op = { op: "applyParagraphStyle"; block: string; paragraph: ParagraphSettings };

const choice = (values: readonly string[]): JsonSchema => ({ type: "string", enum: [...values] });
const obj = (properties: Record<string, JsonSchema>, required?: string[]): JsonSchema => ({
  type: "object", additionalProperties: false, properties, ...(required ? { required } : {}),
});
const border = obj({
  type: choice(borderTypes),
  color: { type: "string", description: "RGB #RRGGBB." },
  sizeEighthPt: { type: "integer", description: "Line width in eighths of a point, 2–96." },
  spacePt: { type: "integer", description: "Padding in points, 0–31." },
  frame: { type: "boolean" }, shadow: { type: "boolean" },
}, ["type"]);
const tab = obj({
  positionTwips: { type: "integer" }, alignment: choice(alignments), leader: choice(leaders),
}, ["positionTwips"]);
const paragraph = obj({
  styleId: { type: "string" },
  tabStops: { type: "array", items: tab },
  borders: obj(Object.fromEntries(edges.map(key => [key, border]))),
});

export const definitions: Record<Op["op"], OpDefinition> = {
  applyParagraphStyle: {
    label: "Apply paragraph style", fields: ["block", "paragraph"], properties: { paragraph },
    help: "Set paragraph.styleId from docx_read with styles:true, replace direct tabStops (20 twips per point, [] to reset), or change specified borders (type none to clear).",
    tracking: "native",
  },
};

function options(value: unknown, schema: JsonSchema) {
  if (!isRecord(value) || Object.keys(value).some(key => !Object.hasOwn(schema.properties!, key)))
    throw invalid("Unexpected paragraph style settings.");
  return Object.fromEntries(Object.entries(value).filter(([, v]) => v != null));
}
function integer(value: unknown, lo: number, hi: number): value is number {
  return typeof value === "number" && Number.isInteger(value) && lo <= value && value <= hi;
}
function member(values: readonly string[], value: unknown) {
  return typeof value === "string" && values.includes(value);
}

export function parse(value: Record<string, unknown>): Op {
  const input = options(value.paragraph, paragraph);
  if (!Object.keys(input).length) throw invalid("Supply a styleId, tabStops or borders.");
  if (input.styleId !== undefined && (typeof input.styleId !== "string" ||
      !input.styleId.trim() || /[\x00-\x1f]/.test(input.styleId)))
    throw invalid("Supply an existing paragraph style ID.");
  if (input.tabStops !== undefined) {
    if (!Array.isArray(input.tabStops) || input.tabStops.length > 64)
      throw invalid("Supply up to 64 tab stops.");
    const seen = new Set<number>();
    input.tabStops = input.tabStops.map((item): Tab => {
      const stop = options(item, tab);
      if (!integer(stop.positionTwips, -31680, 31680) || seen.has(stop.positionTwips) ||
          (stop.alignment !== undefined && !member(alignments, stop.alignment)) ||
          (stop.leader !== undefined && (!member(leaders, stop.leader) || stop.alignment === "clear")))
        throw invalid("Each tab stop needs a unique positionTwips and valid alignment and leader.");
      seen.add(stop.positionTwips);
      return { alignment: "left", ...stop, positionTwips: stop.positionTwips };
    }).sort((a, b) => a.positionTwips - b.positionTwips);
  }
  if (input.borders !== undefined) {
    const sides = options(input.borders, paragraph.properties!.borders!);
    if (!Object.keys(sides).length) throw invalid("Choose at least one paragraph border.");
    for (const [edge, value] of Object.entries(sides)) {
      const item = options(value, border);
      if (!member(borderTypes, item.type) ||
          (item.color !== undefined && (typeof item.color !== "string" || !/^#[a-fA-F\d]{6}$/.test(item.color))) ||
          (item.sizeEighthPt !== undefined && !integer(item.sizeEighthPt, 2, 96)) ||
          (item.spacePt !== undefined && !integer(item.spacePt, 0, 31)) ||
          (item.shadow !== undefined && typeof item.shadow !== "boolean") ||
          (item.frame !== undefined && typeof item.frame !== "boolean"))
        throw invalid("Invalid paragraph border type, color, line width, padding or flags.");
      sides[edge] = item;
    }
    input.borders = sides;
  }
  return { op: "applyParagraphStyle", block: blockId(value, "block", true), paragraph: input as ParagraphSettings };
}

function changes(settings: ParagraphSettings): PropertyChanges {
  const edits: PropertyChanges = {};
  if (settings.styleId) {
    edits.pStyle = { val: settings.styleId };
    edits.outlineLvl = null;
  }
  if (settings.tabStops) {
    const stops = settings.tabStops.map(stop =>
      `<w:tab w:val="${stop.alignment}" w:pos="${stop.positionTwips}"` +
      (stop.leader ? ` w:leader="${stop.leader}"` : "") + "/>"
    );
    edits.tabs = stops.length ? () => "<w:tabs>" + stops.join("") + "</w:tabs>" : null;
  }
  return edits;
}

const inheritedProperties = {
  align: "jc", snapToGrid: "snapToGrid", textAlignment: "textAlignment", numbering: "numPr",
  spacing: "spacing", indent: "ind", backgroundColor: "shd", tabStops: "tabs",
  contextualSpacing: "contextualSpacing", keepNext: "keepNext", keepLines: "keepLines",
  widowControl: "widowControl", pageBreakBefore: "pageBreakBefore",
} as const;

/** Carry over directly specified properties while changing the inherited layer. */
function styledParagraph(
  source: ParagraphNode, definition: ParagraphStyleDefinition, direct: Set<string>, raw: string
): ParagraphNode {
  const style: ParagraphStyle = {
    ...source.style, styleId: definition.id, styleName: definition.name, headingLevel: definition.headingLevel,
  };
  for (const [key, name] of Object.entries(inheritedProperties)) {
    if (direct.has("w:" + name)) continue;
    const field = key as keyof typeof inheritedProperties;
    if (definition[field] === undefined) delete style[field];
    else Object.assign(style, { [key]: definition[field] });
  }
  const borders = { ...definition.borders };
  for (const edge of edges) {
    if ((!raw || direct.has("w:" + edge)) && source.style?.borders?.[edge])
      borders[edge] = source.style.borders[edge];
  }
  style.borders = Object.keys(borders).length ? borders : undefined;

  const mark = source.sourceParagraphMarkFormatting;
  const inherited: TextStyle = { ...mark?.defaultStyle, ...definition.runStyle };
  const paragraphMarkStyle = { ...inherited, ...mark?.characterStyle, ...mark?.directStyle };
  const simple = !!raw && !/<w:rPr\b/.test(raw);
  const children = source.children.map(child => {
    if (child.type !== "text" || child.link || child.noteReference || child.fieldInstruction) return child;
    return { ...child, style: simple ? { ...inherited } : { ...inherited, ...child.style } };
  });
  return {
    ...source, style, children, paragraphMarkStyle,
    sourceParagraphMarkStyle: paragraphMarkStyle,
    sourceRunProvenance: provenanceOf(children.filter(child => child.type === "text")),
  };
}

function update(
  source: ParagraphNode, settings: ParagraphSettings, definition?: ParagraphStyleDefinition
): ParagraphNode {
  const raw = currentParagraphXml(source);
  let paragraph = source;
  if (raw) {
    const tree = xmlTree(raw);
    if (tree.root.tagName !== "w:p" || tree.raw(tree.root) !== raw.trim())
      throw new OpFailure("unsupported_target", "Cannot locate standalone paragraph properties.");
    const prior = tree.children(tree.root).find(el => el.tagName === "w:pPr");
    const edits = changes(settings);
    if (settings.borders) {
      const borders: PropertyChanges = {};
      for (const [edge, border] of Object.entries(settings.borders)) {
        borders[edge] = {
          val: border.type, sz: border.sizeEighthPt, color: border.color?.slice(1).toUpperCase(),
          space: border.spacePt, frame: border.frame, shadow: border.shadow,
          themeColor: undefined, themeTint: undefined, themeShade: undefined,
        };
      }
      edits.pBdr = element => properties(tree, element, "pBdr", borders);
    }
    const props = properties(tree, prior, "pPr", edits);
    const sourceXml = replaceProperties(tree, tree.root, prior, props);
    if (sourceXml === raw) return source;
    if (definition) {
      const direct = prior ? tree.children(prior) : [];
      const borders = direct.find(el => el.tagName === "w:pBdr");
      const names = new Set([...direct, ...(borders ? tree.children(borders) : [])].map(el => el.tagName));
      paragraph = styledParagraph(source, definition, names, raw);
    }
    paragraph = { ...paragraph, sourceXml, sourceTextPatch: undefined };
  } else {
    if (source.sourceXml)
      throw new OpFailure("unsupported_target", "Cannot preserve pending text while applying this style.");
    if (definition) {
      const direct = new Set(Object.entries(inheritedProperties).flatMap(([key, name]) =>
        source.style?.[key as keyof typeof inheritedProperties] === undefined ? [] : ["w:" + name]
      ));
      paragraph = styledParagraph(source, definition, direct, "");
    }
  }
  const style = { ...paragraph.style };
  if (settings.tabStops) style.tabStops = settings.tabStops.map(stop => ({ ...stop }));
  if (settings.borders) style.borders = { ...style.borders, ...settings.borders };
  return { ...paragraph, style };
}

export function apply(model: DocModel, op: Op, options: DocxApplyOpsOptions): Step {
  const index = indexDocxBlocks(model);
  const entry = requireParagraph(index, op.block);
  const { styleId } = op.paragraph;
  const definition = styleId ? model.metadata.paragraphStyles.find(style => style.id === styleId) : undefined;
  if (styleId && !definition)
    throw invalid("Unknown styleId. Read the available paragraph styles with styles:true.");
  let paragraph: ParagraphNode;
  try {
    paragraph = update(entry.node, op.paragraph, definition);
  } catch (error) {
    if (error instanceof OpFailure) throw error;
    throw new OpFailure("unsupported_target", "Cannot preserve malformed paragraph formatting.", { block: entry.id });
  }
  if (paragraph === entry.node) return unchanged(op.op, model);
  const rewritten: string[] = [];
  if (entry.cellPath) {
    const { rowIndex, cellIndex } = entry.cellPath;
    const next = replaceTableCellParagraph(model, entry.bodyIndex, rowIndex, cellIndex, entry.node, paragraph, {
      matchByPosition: true,
      onDiscardSource(table) {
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
