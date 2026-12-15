import {
  escapeXmlText,
  setXmlAttribute,
  type DocModel,
  type ImageRunNode,
  type ParagraphNode,
} from "@extend-ai/react-docx-doc-model";
import { drawingChartData, type DrawingChart } from "@extend-ai/react-docx-serializer";
import { currentParagraphXml, replaceTableCellParagraph, splitParagraphChildrenAtTextOffsets } from "@extend-ai/react-docx-editor-ops";
import { indexDocxBlocks } from "./blocks";
import { drawingKind, namespaces, previewDrawing } from "./drawing-preview";
import {
  blockId, invalid, materializeParagraph, OpFailure, refuseLoss, requireParagraph, unchanged,
  type DocxApplyOpsOptions, type OpDefinition, type Step,
} from "./op-core";
import { protectedKindsInParagraph, protectedKindsInTableFrame } from "./protect";
import { inside, xmlTree } from "./revision-xml";
import { splitParagraphSource } from "./split-paragraph";
import { paragraphText } from "./text";
import type { JsonSchema } from "./tool";

const presets = [
  "rect", "roundRect", "ellipse", "triangle", "rtTriangle", "diamond", "parallelogram",
  "trapezoid", "pentagon", "hexagon", "octagon", "star5", "star6", "heart", "cloud",
  "line", "rightArrow", "leftArrow", "upArrow", "downArrow", "leftRightArrow",
  "chevron", "plus", "flowChartProcess", "flowChartDecision", "flowChartTerminator",
] as const;
const wraps = ["inline", "square", "topAndBottom", "behindText", "inFrontOfText"] as const;
const alignments = ["left", "center", "right"] as const;
interface Frame {
  widthPx?: number;
  heightPx?: number;
  alt?: string;
  wrap?: typeof wraps[number];
  xPx?: number;
  yPx?: number;
}
interface ShapeStyle {
  fill?: string;
  stroke?: string;
  strokeWidthPt?: number;
  rotation?: number;
  align?: typeof alignments[number];
  fontSizePt?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
}
type Shape = Frame & ShapeStyle & (
  | { kind: "textBox"; text: string }
  | { kind: "shape"; preset: typeof presets[number]; text?: string }
);
type Drawing = Shape | (Frame & { kind: "chart"; chart: DrawingChart }) | { kind: "equation"; equation: string };
type Format = Frame & Pick<ShapeStyle, "fill" | "stroke" | "strokeWidthPt" | "rotation">;

export type Op =
  | { op: "insertDrawing"; block: string; drawing: Drawing & { offset?: number } }
  | { op: "replaceDrawing"; block: string; drawing: Drawing & { index: number } }
  | { op: "formatDrawing"; block: string; drawing: Format & { index: number } }
  | { op: "deleteDrawing"; block: string; drawing: { index: number } };

const number: JsonSchema = { type: "number" };
const text: JsonSchema = { type: "string" };
const color: JsonSchema = { type: "string", description: "RGB #RRGGBB or none" };
const frameFields = {
  widthPx: number, heightPx: number, alt: text,
  wrap: { type: "string", enum: [...wraps] }, xPx: number, yPx: number,
};
const shapeFields = {
  text, fill: color, stroke: color, strokeWidthPt: number, rotation: number,
  align: { type: "string", enum: [...alignments] }, fontSizePt: number,
  color: { type: "string", description: "Text RGB #RRGGBB" },
  bold: { type: "boolean" }, italic: { type: "boolean" },
};
const properties: Record<string, JsonSchema> = {
  drawing: {
    type: "object", additionalProperties: false,
    properties: {
      kind: { type: "string", enum: ["textBox", "shape", "chart", "equation"] },
      index: { type: "integer", description: "1-based among the paragraph's pictures, including all drawings" },
      offset: { type: "integer", description: "Insert at UTF-16 text offset, default end" },
      preset: { type: "string", enum: [...presets] },
      ...frameFields, ...shapeFields,
      equation: { type: "string", description: "Unicode math with ^, _, groups in braces, \\frac{...}{...} and \\sqrt{...}" },
      chart: {
        type: "object", additionalProperties: false, required: ["chartType", "categories", "series"],
        properties: {
          chartType: { type: "string", enum: ["column", "bar", "line", "pie", "area", "doughnut"] },
          title: text,
          categories: { type: "array", items: text },
          series: {
            type: "array",
            items: {
              type: "object", additionalProperties: false, required: ["name", "values"],
              properties: { name: text, values: { type: "array", items: number } },
            },
          },
        },
      },
    },
  },
};
const formatFields = [...Object.keys(frameFields), "fill", "stroke", "strokeWidthPt", "rotation"];
const contentFields = Object.keys(properties.drawing!.properties!).filter(key => key !== "index" && key !== "offset");
function drawingFields(names: string[]) {
  const source = properties.drawing!;
  return {
    drawing: {
      ...source,
      properties: Object.fromEntries(names.map(key => [key, source.properties![key]!])),
    },
  };
}

export const definitions: Record<Op["op"], OpDefinition> = {
  insertDrawing: {
    fields: ["block", "drawing"], properties: drawingFields(["offset", ...contentFields]), label: "Insert drawing",
    help: "block + drawing with kind textBox (text), shape (preset, optional text), chart (chart) or equation (equation). Optional offset, dimensions and wrapping. Floating xPx and yPx are relative to the column and paragraph.",
  },
  replaceDrawing: {
    fields: ["block", "drawing"], properties: drawingFields(["index", ...contentFields]), label: "Replace drawing",
    help: "block + drawing containing a 1-based index from pictures and a complete new drawing, including kind and content.",
  },
  formatDrawing: {
    fields: ["block", "drawing"], properties: drawingFields(["index", ...formatFields]), label: "Format drawing",
    help: "Set drawing.index and widthPx, heightPx, alt, wrap, xPx or yPx for an existing chart, shape or text box. Shapes also support fill, stroke, strokeWidthPt and rotation in degrees.",
  },
  deleteDrawing: {
    fields: ["block", "drawing"], properties: drawingFields(["index"]), label: "Delete drawing",
    help: "block + drawing containing only the 1-based index from pictures for a shape, text box, chart or equation.",
  },
};

function validText(value: unknown, max: number): value is string {
  return typeof value === "string" && value.length <= max && !/[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u.test(value);
}
function bounded(value: unknown, min: number, max: number): value is number {
  return typeof value === "number" && value >= min && value <= max;
}
function checkKeys(source: Record<string, unknown>, keys: string[]) {
  for (const key of Object.keys(source)) {
    if (!keys.includes(key)) throw invalid(`Unexpected drawing property "${key}".`);
  }
}

export function parse(value: Record<string, unknown>): Op {
  const block = blockId(value, "block", true);
  const raw = value.drawing;
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) throw invalid("Supply a drawing object.");
  const d = { ...raw } as Record<string, unknown>;
  const keys = [value.op === "insertDrawing" ? "offset" : "index"];
  if (value.op !== "insertDrawing") {
    if (typeof d.index !== "number" || !Number.isSafeInteger(d.index) || d.index < 1)
      throw invalid("drawing.index must be a 1-based picture index.");
    if (value.op === "deleteDrawing") {
      checkKeys(d, keys);
      return { op: "deleteDrawing", block, drawing: { index: d.index } };
    }
  }
  if (d.offset !== undefined && (!Number.isSafeInteger(d.offset) || Number(d.offset) < 0))
    throw invalid("drawing.offset must be a non-negative integer.");
  const format = value.op === "formatDrawing";
  if (format) {
    if (Object.keys(d).length < 2 || d.kind !== undefined) throw invalid("Supply formatting properties and index, omitting kind.");
  } else keys.push("kind");
  if (d.kind === "equation") {
    keys.push("equation");
    if (!validText(d.equation, 4096) || !d.equation.trim())
      throw invalid("Supply a nonempty equation of up to 4096 characters.");
    equationXml(d.equation);
  } else {
    if (!format) keys.push(...Object.keys(frameFields));
    for (const k of ["widthPx", "heightPx"]) {
      if (d[k] !== undefined && !bounded(d[k], 1, 10000)) throw invalid(`${k} must be 1 to 10000.`);
    }
    if (d.alt !== undefined && !validText(d.alt, 1024)) throw invalid("Invalid alt text.");
    if (d.wrap !== undefined && !wraps.some(wrap => d.wrap === wrap)) throw invalid("Invalid wrap.");
    for (const k of ["xPx", "yPx"]) {
      if (d[k] !== undefined && (!bounded(d[k], -10000, 10000) || (!format && !d.wrap) || d.wrap === "inline"))
        throw invalid(`${k} requires floating wrap and a value from -10000 to 10000.`);
    }
    if (d.kind === "chart") {
      keys.push("chart");
      try { drawingChartData(d.chart as DrawingChart); }
      catch (e) { throw invalid(e instanceof Error ? e.message : "Invalid drawing.chart."); }
    } else if (format || d.kind === "textBox" || d.kind === "shape") {
      keys.push(...(format ? formatFields : Object.keys(shapeFields)));
      if (d.kind === "shape") {
        keys.push("preset");
        if (!presets.some(p => p === d.preset)) throw invalid("Choose a supported shape preset.");
      }
      if ((d.kind === "textBox" || d.text !== undefined) && !validText(d.text, 32768))
        throw invalid("Supply drawing.text of up to 32768 characters.");
      for (const k of ["fill", "stroke", "color"]) {
        const v = d[k];
        if (v !== undefined && !(k !== "color" && v === "none") && (typeof v !== "string" || !/^#?[\da-f]{6}$/i.test(v)))
          throw invalid(`Invalid drawing.${k} color.`);
      }
      if (d.align !== undefined && !alignments.some(a => d.align === a)) throw invalid("Invalid drawing.align.");
      if (d.rotation !== undefined && !bounded(d.rotation, -360, 360)) throw invalid("Invalid drawing.rotation.");
      if (d.strokeWidthPt !== undefined && !bounded(d.strokeWidthPt, 0, 1584)) throw invalid("Invalid drawing.strokeWidthPt.");
      if (d.fontSizePt !== undefined && !bounded(d.fontSizePt, 1, 1638)) throw invalid("Invalid drawing.fontSizePt.");
      for (const k of ["bold", "italic"]) if (d[k] !== undefined && typeof d[k] !== "boolean") throw invalid(`Invalid drawing.${k}.`);
    } else throw invalid("drawing.kind must be textBox, shape, chart or equation.");
  }
  checkKeys(d, keys);
  return { op: value.op, block, drawing: d } as Op;
}
const symbols: Record<string, string> = {
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", theta: "θ", lambda: "λ", mu: "μ",
  pi: "π", rho: "ρ", sigma: "σ", tau: "τ", phi: "φ", omega: "ω", Delta: "Δ", Omega: "Ω",
  times: "×", div: "÷", cdot: "⋅", pm: "±", le: "≤", ge: "≥", neq: "≠", approx: "≈",
  sum: "∑", prod: "∏", int: "∫", infty: "∞", partial: "∂", to: "→",
};

function equationXml(input: string): string {
  const tokens = input.match(/\\(?:[a-zA-Z]+|.)|./gsu)!;
  const run = (s: string) => `<m:r><m:t>${escapeXmlText(s)}</m:t></m:r>`;
  const malformed = () => invalid("Invalid equation. Use Unicode symbols, paired braces and complete script or fraction arguments.");
  let i = 0;
  function atom(depth: number): string {
    if (depth > 32) throw invalid("Equation nested too deeply.");
    const token = tokens[i++];
    if (!token || ["}", "^", "_"].includes(token)) throw malformed();
    if (token === "{") {
      const body = sequence(depth + 1);
      if (tokens[i++] !== "}" || !body) throw malformed();
      return body;
    }
    if (token === "\\frac") {
      return `<m:f><m:num>${atom(depth + 1)}</m:num><m:den>${atom(depth + 1)}</m:den></m:f>`;
    }
    if (token === "\\sqrt") {
      return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${atom(depth + 1)}</m:e></m:rad>`;
    }
    if (!token.startsWith("\\")) return run(token);
    const code = token.slice(1);
    if (Object.hasOwn(symbols, code)) return run(symbols[code]!);
    if (["{", "}", "^", "_", "\\", " "].includes(code)) return run(code);
    throw invalid("Unsupported equation command. Use the corresponding Unicode symbol.");
  }
  function sequence(depth: number): string {
    let xml = "";
    while (i < tokens.length && tokens[i] !== "}") {
      const value = atom(depth);
      let sub = "", sup = "";
      while (tokens[i] === "^" || tokens[i] === "_") {
        if (tokens[i++] === "^") {
          if (sup) throw malformed();
          sup = `<m:sup>${atom(depth + 1)}</m:sup>`;
        } else {
          if (sub) throw malformed();
          sub = `<m:sub>${atom(depth + 1)}</m:sub>`;
        }
      }
      const tag = sub && sup ? "sSubSup" : sub ? "sSub" : "sSup";
      xml += sub || sup ? `<m:${tag}><m:e>${value}</m:e>${sub}${sup}</m:${tag}>` : value;
    }
    return xml;
  }
  const body = sequence(0);
  if (i !== tokens.length || !body) throw malformed();
  return `<m:oMath xmlns:m="${namespaces.m}">${body}</m:oMath>`;
}

const rgb = (value: string) => value.replace(/^#/, "").toUpperCase();
const emu = (pixels: number) => Math.round(pixels * 9525);
const fillXml = (value: string) => value === "none"
  ? "<a:noFill/>"
  : `<a:solidFill><a:srgbClr val="${rgb(value)}"/></a:solidFill>`;

function shapeXml(d: Shape, size: string) {
  const box = d.kind === "textBox";
  const preset = box ? "rect" : d.preset;
  const rotation = d.rotation ? ` rot="${Math.round(d.rotation * 60000)}"` : "";
  const fill = d.fill ?? (box || preset === "line" ? "none" : "DCE6F1");
  const stroke = d.strokeWidthPt === 0 ? "none" : d.stroke ?? (box ? "none" : "4472C4");
  const properties = [
    d.bold && "<w:b/>", d.italic && "<w:i/>",
    d.color && `<w:color w:val="${rgb(d.color)}"/>`,
    d.fontSizePt && `<w:sz w:val="${Math.round(d.fontSizePt * 2)}"/>`,
  ].filter(Boolean).join("");
  const paragraphs = d.text?.split(/\r\n?|\n/).map(line => {
    const content = line.split("\t").map(t => `<w:t xml:space="preserve">${escapeXmlText(t)}</w:t>`).join("<w:tab/>");
    return `<w:p><w:pPr><w:jc w:val="${d.align ?? (box ? "left" : "center")}"/></w:pPr>` +
      `<w:r>${properties ? "<w:rPr>" + properties + "</w:rPr>" : ""}${content}</w:r></w:p>`;
  }).join("");
  return `<wps:wsp><wps:cNvSpPr${box ? ' txBox="1"' : ""}/><wps:spPr>` +
    `<a:xfrm${rotation}><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm>` +
    `<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${fillXml(fill)}` +
    `<a:ln w="${Math.round((d.strokeWidthPt ?? 1) * 12700)}">${fillXml(stroke)}</a:ln></wps:spPr>` +
    (paragraphs ? `<wps:txbx><w:txbxContent>${paragraphs}</w:txbxContent></wps:txbx>` : "") +
    `<wps:bodyPr anchor="${box ? "t" : "ctr"}"/></wps:wsp>`;
}

function drawingXml(d: Exclude<Drawing, { kind: "equation" }>, id: number) {
  const chart = d.kind === "chart";
  const size = `cx="${emu(d.widthPx ?? (chart ? 480 : 240))}" cy="${emu(d.heightPx ?? (chart ? 280 : 96))}"`;
  const uri = chart ? namespaces.c : namespaces.wps;
  const content = chart ? `<c:chart r:id="rIdAgentChart${id}"/>` : shapeXml(d, size);
  const alt = escapeXmlText(d.alt ?? "").replaceAll('"', "&quot;");
  const body = `<wp:docPr id="${id}" name="${d.kind} ${id}" descr="${alt}"/>` +
    `<a:graphic><a:graphicData uri="${uri}">${content}</a:graphicData></a:graphic>`;
  const extent = `<wp:extent ${size}/>`;
  const wrap = d.wrap === "square" ? '<wp:wrapSquare wrapText="bothSides"/>'
    : d.wrap === "topAndBottom" ? "<wp:wrapTopAndBottom/>" : "<wp:wrapNone/>";
  const frame = !d.wrap || d.wrap === "inline" ? `<wp:inline>${extent}${body}</wp:inline>` :
    `<wp:anchor simplePos="0" relativeHeight="${id}" behindDoc="${d.wrap === "behindText" ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${emu(d.xPx ?? 0)}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${emu(d.yPx ?? 0)}</wp:posOffset></wp:positionV>` +
    `${extent}${wrap}${body}</wp:anchor>`;
  const extra = chart ? `xmlns:c="${uri}" xmlns:r="${namespaces.r}"` : `xmlns:wps="${uri}"`;
  return `<w:drawing xmlns:wp="${namespaces.wp}" xmlns:a="${namespaces.a}" ${extra}>${frame}</w:drawing>`;
}

// Choose stable high ids so replayed edits address the same text box.
function drawingId(model: DocModel, p: ParagraphNode, d: Drawing) {
  let hash = 2166136261;
  const seed = JSON.stringify([p.blockId, p.children.length, d]);
  for (let i = 0; i < seed.length; i++) hash = Math.imul(hash ^ seed.charCodeAt(i), 16777619);
  const used = new Set<number>();
  for (const { node } of indexDocxBlocks(model, "all").entries) {
    if (node.type !== "paragraph") continue;
    const markup = node.sourceXml ?? node.children.map(child => child.type === "image" ? child.sourceXml : "").join("");
    for (const m of markup.matchAll(/<wp:docPr\b[^>]*\bid=["'](\d+)["']/g)) used.add(Number(m[1]));
  }
  let id = 1000000 + (hash >>> 0) % 100000000;
  while (used.has(id)) id++;
  return id;
}

function create(model: DocModel, p: ParagraphNode, d: Drawing) {
  const id = drawingId(model, p, d);
  const sourceXml = d.kind === "equation" ? equationXml(d.equation) : drawingXml(d, id);
  const run = d.kind === "equation" ? sourceXml : `<w:r>${sourceXml}</w:r>`;
  const chart = d.kind === "chart" ? {
    chartData: drawingChartData(d.chart),
    chartPartName: `word/charts/chartAgent${id}.xml`,
  } : undefined;
  const image = previewDrawing(run, chart);
  image.sourceXml = sourceXml;
  image.blockId = `${p.blockId}/drawing/${id}`;
  image.contentNodes?.forEach((node, i) => { node.blockId = `${image.blockId}/content/${i}`; });
  return { run, image };
}

function insert(p: ParagraphNode, xml: string | undefined, next: ReturnType<typeof create>, offset?: number) {
  const text = paragraphText(p);
  const at = offset ?? text.length;
  if (at > text.length || (at > 0 && /[\ud800-\udbff]/.test(text[at - 1]))) throw invalid("Invalid drawing text offset.");
  let sourceXml: string | undefined;
  let children: ParagraphNode["children"];
  if (at === text.length || at === 0) {
    const append = at === text.length;
    children = append ? [...p.children, next.image] : [next.image, ...p.children];
    if (xml) {
      const tree = xmlTree(xml);
      const props = tree.children(tree.root).find(el => el.tagName === "w:pPr");
      const where = append ? tree.root.closeStart : props?.end ?? tree.root.openEnd;
      sourceXml = tree.root.selfClosing ? inside(tree.root, next.run)
        : xml.slice(0, where) + next.run + xml.slice(where);
    }
  } else {
    const split = xml && splitParagraphSource(xml, text, at);
    if ((xml && !split) || p.children.some(c => c.type !== "text" || c.fieldInstruction || c.noteReference))
      throw new OpFailure("unsupported_target", "This offset crosses structured content. Insert at the start or end instead.");
    if (split) {
      const left = xmlTree(split.before);
      const right = xmlTree(split.after);
      const suffix = right.children(right.root).filter(el => el.tagName !== "w:pPr").map(right.raw).join("");
      sourceXml = inside(left.root, left.inner(left.root) + next.run + suffix);
    }
    const { beforeChildren, afterChildren } = splitParagraphChildrenAtTextOffsets(p, text, at, at);
    children = [...beforeChildren, next.image, ...afterChildren];
  }
  return { children, sourceXml };
}

function target(xml: string, p: ParagraphNode, image: ImageRunNode) {
  const tree = xmlTree(xml);
  const copies = p.children.filter(c => c.type === "image" && c.sourceXml === image.sourceXml);
  const occurrences = tree.elements.filter(el => el.end - el.start === image.sourceXml?.length && tree.raw(el) === image.sourceXml);
  const el = occurrences[copies.indexOf(image)];
  const failure = () => new OpFailure("unsupported_target", "Cannot safely isolate this drawing from surrounding content.");
  if (!el || occurrences.length !== copies.length) throw failure();
  const envelope = tree.elements.find(e => e.start < el.start && e.end > el.end && e.tagName === "mc:AlternateContent");
  let run = envelope ?? el;
  if (run.parentStart !== tree.root.start) {
    const parent = tree.children(tree.root).find(e => e.start === run.parentStart);
    if (parent?.tagName !== "w:r" || tree.children(parent).some(child => child !== run && child.tagName !== "w:rPr"))
      throw failure();
    run = parent;
  }
  if (!["w:r", "m:oMath", "m:oMathPara", "mc:AlternateContent"].includes(run.tagName)) throw failure();
  return run;
}

function formatImage(image: ImageRunNode, d: Format): ImageRunNode {
  const source = image.sourceXml!;
  const tree = xmlTree(source);
  const chart = drawingKind(image) === "chart";
  const frame = tree.children(tree.root)[0];
  const unsupported = () => new OpFailure("unsupported_target", "Cannot safely format this drawing in place.");
  if (tree.root.tagName !== "w:drawing" || !frame || !["wp:anchor", "wp:inline"].includes(frame.tagName))
    throw unsupported();
  const children = tree.children(frame);
  const extent = children.find(el => el.tagName === "wp:extent");
  const props = children.find(el => el.tagName === "wp:docPr");
  if (!extent || !props) throw unsupported();
  const edits: {start: number; end: number; value: string}[] = [];
  type Element = typeof frame;
  const set = (el: Element, value: string) => edits.push({ start: el.start, end: el.end, value });
  const tag = (el: Element, value: string) => edits.push({ start: el.start, end: el.openEnd, value });
  const add = (at: number, value: string) => edits.push({ start: at, end: at, value });
  const resize = (el: Element) => {
    let open = el.openTag;
    if (d.widthPx !== undefined) open = setXmlAttribute(open, "cx", String(emu(d.widthPx)));
    if (d.heightPx !== undefined) open = setXmlAttribute(open, "cy", String(emu(d.heightPx)));
    tag(el, open);
  };
  if ((d.widthPx || d.heightPx) && children.some(el => el.tagName.startsWith("wp14:sizeRel"))) throw unsupported();
  resize(extent);
  if (d.alt !== undefined)
    tag(props, setXmlAttribute(props.openTag, "descr", escapeXmlText(d.alt).replaceAll('"', "&quot;").replaceAll("'", "&apos;")));

  const anchored = frame.tagName === "wp:anchor";
  const convert = d.wrap !== undefined && anchored === (d.wrap === "inline");
  const floating = d.wrap === undefined ? anchored : d.wrap !== "inline";
  if (!floating && (d.xPx !== undefined || d.yPx !== undefined))
    throw invalid("Set a floating wrap before positioning an inline drawing.");
  let open = frame.openTag;
  if (convert) {
    const name = floating ? "wp:anchor" : "wp:inline";
    open = open.replace(frame.tagName, name);
    edits.push({start: frame.closeStart, end: frame.end, value: `</${name}>`});
    const attributes = { simplePos: "0", relativeHeight: "1", behindDoc: "0", locked: "0", layoutInCell: "1", allowOverlap: "1", hidden: undefined };
    for (const [key, value] of Object.entries(attributes)) open = setXmlAttribute(open, key, floating ? value : undefined);
    if (floating) add(extent.start, '<wp:simplePos x="0" y="0"/>');
    else for (const el of children) {
      if (["wp:simplePos", "wp:positionH", "wp:positionV"].includes(el.tagName) || el.tagName.startsWith("wp:wrap")) set(el, "");
      if (el.tagName.startsWith("wp14:sizeRel")) throw unsupported();
    }
  }
  if (floating) {
    for (const [name, origin, offset] of [["wp:positionH", "column", d.xPx], ["wp:positionV", "paragraph", d.yPx]] as const) {
      if (anchored && offset === undefined) continue;
      const old = children.find(el => el.tagName === name);
      const value = `<${name} relativeFrom="${origin}"><wp:posOffset>${emu(offset ?? 0)}</wp:posOffset></${name}>`;
      if (old) set(old, value);
      else add(extent.start, value);
      open = setXmlAttribute(open, "simplePos", "0");
    }
    if (d.wrap) {
      open = setXmlAttribute(open, "behindDoc", d.wrap === "behindText" ? "1" : "0");
      const wrap = d.wrap === "square" ? '<wp:wrapSquare wrapText="bothSides"/>'
        : d.wrap === "topAndBottom" ? "<wp:wrapTopAndBottom/>" : "<wp:wrapNone/>";
      const old = children.find(el => el.tagName.startsWith("wp:wrap"));
      if (old) set(old, wrap);
      else add(props.start, wrap);
    }
  }
  tag(frame, open);

  if (chart) {
    if (d.fill !== undefined || d.stroke !== undefined || d.strokeWidthPt !== undefined || d.rotation !== undefined)
      throw invalid("Fill, stroke and rotation require a shape or text box.");
  } else {
    const shapes = tree.elements.filter(el => el.tagName === "wps:spPr");
    const shape = shapes[0];
    if (!shape || shapes.length !== 1 || shape.selfClosing || tree.elements.some(el => el.tagName === "wpg:wgp" ||
        /\s(?:r|o):(?:embed|link|id|relid)\s*=/.test(el.openTag))) throw unsupported();
    const parts = tree.children(shape);
    const transform = parts.find(el => el.tagName === "a:xfrm");
    const local = transform && tree.children(transform).find(el => el.tagName === "a:ext");
    if (local) resize(local);
    if (d.rotation !== undefined) {
      if (!transform) throw unsupported();
      tag(transform, setXmlAttribute(transform.openTag, "rot", String(Math.round(d.rotation * 60000))));
    }
    const line = parts.find(el => el.tagName === "a:ln");
    const after = parts.find(el => /^a:(effectLst|effectDag|scene3d|sp3d|extLst)$/.test(el.tagName));
    const paint = (parent: Element, fill: string, at: number) => {
      const prior = tree.children(parent).find(el => /^a:(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/.test(el.tagName));
      if (prior) set(prior, fillXml(fill));
      else add(at, fillXml(fill));
    };
    if (d.fill !== undefined) paint(shape, d.fill, line?.start ?? after?.start ?? shape.closeStart);
    if (d.stroke !== undefined || d.strokeWidthPt !== undefined) {
      const w = d.strokeWidthPt === undefined ? undefined : String(Math.round(d.strokeWidthPt * 12700));
      const stroke = d.strokeWidthPt === 0 ? "none" : d.stroke;
      if (!line || line.selfClosing) {
        let opening = line?.openTag.replace(/\s*\/>$/, ">") ?? "<a:ln>";
        if (w !== undefined) opening = setXmlAttribute(opening, "w", w);
        const value = opening + (stroke ? fillXml(stroke) : "") + "</a:ln>";
        if (line) set(line, value);
        else add(after?.start ?? shape.closeStart, value);
      } else {
        if (w !== undefined) tag(line, setXmlAttribute(line.openTag, "w", w));
        if (stroke !== undefined) paint(line, stroke, line.openEnd);
      }
    }
  }

  let at = 0;
  let sourceXml = "";
  for (const edit of edits.sort((a,b) => a.start - b.start || a.end - b.end)) {
    if (edit.start < at) throw unsupported();
    sourceXml += source.slice(at, edit.start) + edit.value;
    at = edit.end;
  }
  sourceXml += source.slice(at);
  if (sourceXml === source) return image;
  if (!chart) {
    const preview = previewDrawing(`<w:r>${sourceXml}</w:r>`);
    if (preview.contentNodes?.length !== image.contentNodes?.length) throw unsupported();
    return { ...image, ...preview, blockId: image.blockId, sourceXml, contentNodes: image.contentNodes };
  }
  const position = floating ? { ...image.floating } : undefined;
  if (position) {
    if (d.wrap) {
      position.wrapType = d.wrap === "square" || d.wrap === "topAndBottom" ? d.wrap : "none";
      position.behindDocument = d.wrap === "behindText";
    }
    if (!anchored || d.xPx !== undefined)
      Object.assign(position, { xPx: d.xPx ?? 0, horizontalRelativeTo: "column", horizontalAlign: undefined });
    if (!anchored || d.yPx !== undefined)
      Object.assign(position, { yPx: d.yPx ?? 0, verticalRelativeTo: "paragraph", verticalAlign: undefined });
  }
  return {
    ...image, sourceXml, widthPx: d.widthPx ?? image.widthPx, heightPx: d.heightPx ?? image.heightPx,
    alt: d.alt ?? image.alt, floating: position,
  };
}

export function apply(model: DocModel, op: Op, options: DocxApplyOpsOptions): Step {
  const index = indexDocxBlocks(model);
  const entry = requireParagraph(index, op.block);
  const p = entry.node;
  const original = currentParagraphXml(p);
  const xml = original ?? (p.sourceXml || p.children.every(c => c.type === "text" && !c.link)
    ? materializeParagraph(model, p) : undefined);
  let sourceXml: string | undefined;
  let children: ParagraphNode["children"];
  if (op.op === "insertDrawing") {
    ({ sourceXml, children } = insert(p, xml, create(model, p, op.drawing), op.drawing.offset));
  } else {
    const image = p.children.filter(c => c.type === "image")[op.drawing.index - 1];
    if (!image || !drawingKind(image) || !image.sourceXml)
      throw new OpFailure("unsupported_target", "No editable drawing at that picture index.", { block: entry.id });
    const run = xml ? target(xml, p, image) : undefined;
    const removed = run && xml ? xml.slice(run.start, run.end) : image.sourceXml;
    children = p.children.slice();
    if (op.op === "formatDrawing") {
      if (removed.includes("<mc:AlternateContent") || (!xml && !/\/drawing\/\d+$/.test(image.blockId ?? "")))
        throw new OpFailure("unsupported_target", "Cannot format this drawing without changing the original rendering.");
      const next = formatImage(image, op.drawing);
      if (image === next) return unchanged(op.op, model);
      if (xml && run) {
        const updated = removed.replace(image.sourceXml, () => next.sourceXml!);
        sourceXml = xml.slice(0, run.start) + updated + xml.slice(run.end);
      }
      children[children.indexOf(image)] = next;
    } else {
      const next = op.op === "replaceDrawing" ? create(model, p, op.drawing) : undefined;
      const loss = protectedKindsInParagraph({ type: "paragraph", children: [], sourceXml: removed })
        .filter(kind => kind !== "drawing");
      refuseLoss(loss, options, index, entry);
      if (xml && run) sourceXml = xml.slice(0, run.start) + (next?.run ?? "") + xml.slice(run.end);
      children.splice(children.indexOf(image), 1, ...(next ? [next.image] : []));
      if (!children.length) children.push({ type: "text", text: "" });
    }
  }
  const updated: ParagraphNode = {
    ...p, sourceXml, children, sourceTextPatch: undefined, sourceRunProvenance: undefined,
  };
  if (entry.cellPath) {
    const { rowIndex, cellIndex } = entry.cellPath;
    const next = replaceTableCellParagraph(model, entry.bodyIndex, rowIndex, cellIndex, p, updated, {
      matchByPosition: true,
      onDiscardSource: table => {
        const kinds = protectedKindsInTableFrame(table);
        if (table.reviewRows?.length) kinds.push("trackedChange");
        refuseLoss(kinds, options, index, entry);
      },
    });
    if (next === model) throw new OpFailure("unsupported_target", "Cannot locate this table paragraph.");
    model = next;
  } else {
    const nodes = model.nodes.slice();
    nodes[entry.bodyIndex] = updated;
    model = { ...model, nodes };
  }
  return { model, result: { op: op.op, changed: [entry.id], created: [], removed: [] } };
}
