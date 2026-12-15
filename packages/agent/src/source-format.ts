import {
  revisionLinkId,
  type ParagraphNode,
  type ParagraphStyle,
} from "@extend-ai/react-docx-doc-model";
import {
  currentParagraphXml,
  escapeXmlText,
  provenanceOf,
  setXmlAttribute,
  type XmlElementRange as Element,
} from "@extend-ai/react-docx-editor-ops";
import type { DocxTextStyle } from "./format";
import { inside, visibleRuns, xmlTree, type Tree } from "./revision-xml";
import { paragraphText } from "./text";
import type { DocxOp } from "./types";

type Value = string | number | boolean | undefined;
type Attributes = Record<string, Value>;
export type PropertyChanges = Record<string, Attributes | null | ((child?: Element) => string)>;
type Changes = PropertyChanges;
const order = {
  rPr: "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange",
  pPr: "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
  numPr: "ilvl numId numberingChange ins",
  pBdr: "top left bottom right between bar",
};
const propertyOrder = Object.fromEntries(
  Object.entries(order).map(([key, names]) => [key, names.split(" ").map((name) => "w:" + name)])
);

function attributes(tag: string, changes: Attributes) {
  for (const [name, value] of Object.entries(changes)) {
    const encoded =
      value === undefined
        ? undefined
        : typeof value === "boolean"
        ? value
          ? "1"
          : "0"
        : escapeXmlText(String(value)).replaceAll('"', "&quot;").replaceAll("'", "&apos;");
    tag = setXmlAttribute(tag, "w:" + name, encoded);
  }
  return tag;
}

/** Edit direct properties only. Old properties within a revision are immutable. */
export function properties(
  tree: Tree,
  parent: Element | undefined,
  kind: keyof typeof order,
  changes: Changes,
  numbering?: ParagraphStyle["numbering"]
): string {
  const names = propertyOrder[kind]!;
  const additions = new Set(Object.keys(changes));
  const children = parent ? tree.children(parent) : [];
  for (const child of children) {
    if (child.tagName.startsWith("w:")) additions.delete(child.tagName.slice(2));
  }
  const pending = names.filter((name) => additions.has(name.slice(2)));
  function write(tag: string, child?: Element) {
    const edits =
      tag.startsWith("w:") && Object.hasOwn(changes, tag.slice(2))
        ? changes[tag.slice(2)]
        : undefined;
    if (edits === null) return "";
    if (edits === undefined) return child ? tree.raw(child) : "";
    if (typeof edits === "function") return edits(child);
    if (tag === "w:numPr" && numbering)
      return properties(tree, child, "numPr", {
        ilvl: { val: numbering.ilvl },
        numId: { val: numbering.numId },
      });
    const open = child?.openTag ?? "<" + tag + "/>";
    return attributes(open, edits) + (child ? tree.raw(child).slice(open.length) : "");
  }
  let body = "";
  let cursor = parent?.openEnd ?? 0;
  for (const child of children) {
    if (parent && cursor < child.start)
      body += tree.raw(parent).slice(cursor - parent.start, child.start - parent.start);
    const rank = names.indexOf(child.tagName);
    while (pending.length && names.indexOf(pending[0]!) < rank) body += write(pending.shift()!);
    body += write(child.tagName, child);
    cursor = child.end;
  }
  if (parent && cursor < parent.closeStart)
    body += tree.raw(parent).slice(cursor - parent.start, parent.closeStart - parent.start);
  for (const tag of pending) body += write(tag);
  if (parent && body === tree.inner(parent)) return tree.raw(parent);
  if (!body && (!parent || /^<w:\w+\s*\/?>$/.test(parent.openTag))) return "";
  return parent ? inside(parent, body) : "<w:" + kind + ">" + body + "</w:" + kind + ">";
}

function runChanges(style: DocxTextStyle, prior: Set<string>) {
  const patch: Changes = {};
  const flag = (tag: string, value: boolean | undefined) => {
    if (value !== undefined) patch[tag] = { val: value };
  };
  flag("b", style.bold);
  flag("i", style.italic);
  if (prior.has("w:bCs")) flag("bCs", style.bold);
  if (prior.has("w:iCs")) flag("iCs", style.italic);
  flag("caps", style.allCaps);
  flag("smallCaps", style.smallCaps);
  flag("strike", style.strike);
  if (style.strike !== undefined && prior.has("w:dstrike")) patch.dstrike = null;
  if (style.underline !== undefined) patch.u = { val: style.underline ? "single" : "none" };
  if (style.fontFamily !== undefined) {
    const name = style.fontFamily;
    patch.rFonts = {
      ascii: name,
      hAnsi: name,
      eastAsia: name,
      cs: name,
      asciiTheme: undefined,
      hAnsiTheme: undefined,
      eastAsiaTheme: undefined,
      cstheme: undefined,
      csTheme: undefined,
    };
  }
  if (style.fontSizePt !== undefined) {
    patch.sz = { val: style.fontSizePt * 2 };
    if (prior.has("w:szCs")) patch.szCs = patch.sz;
  }
  if (style.characterSpacingTwips !== undefined)
    patch.spacing = { val: style.characterSpacingTwips };
  if (style.color)
    patch.color = {
      val: style.color.slice(1),
      themeColor: undefined,
      themeTint: undefined,
      themeShade: undefined,
    };
  if (style.highlight)
    patch.highlight = style.highlight === "none" ? null : { val: style.highlight };
  if (style.verticalAlign) patch.vertAlign = { val: style.verticalAlign };
  return patch;
}

function paragraphChanges(op: Extract<DocxOp, { op: "setParagraphStyle" }>, style: ParagraphStyle) {
  const changes: Changes = {};
  if (op.heading !== undefined) {
    changes.pStyle = style.styleId ? { val: style.styleId } : null;
    changes.outlineLvl = op.heading ? { val: op.heading - 1 } : null;
  }
  if (op.align !== undefined)
    changes.jc = op.align ? { val: op.align === "justify" ? "both" : op.align } : null;
  const layout = op.layout;
  if (!layout) return changes;
  for (const flag of ["keepNext", "keepLines", "widowControl", "pageBreakBefore"] as const)
    if (layout[flag] !== undefined) changes[flag] = { val: layout[flag] };
  if (layout.backgroundColor)
    changes.shd = {
      val: "clear",
      fill: layout.backgroundColor.slice(1),
      themeFill: undefined,
      themeFillTint: undefined,
      themeFillShade: undefined,
    };
  const spacing: Attributes = {};
  if (layout.beforePt !== undefined)
    Object.assign(spacing, {
      before: style.spacing?.beforeTwips,
      beforeLines: undefined,
      beforeAutospacing: false,
    });
  if (layout.afterPt !== undefined)
    Object.assign(spacing, {
      after: style.spacing?.afterTwips,
      afterLines: undefined,
      afterAutospacing: false,
    });
  if (layout.lineSpacing !== undefined)
    Object.assign(spacing, { line: style.spacing?.lineTwips, lineRule: "auto" });
  if (Object.keys(spacing).length) changes.spacing = spacing;
  if (layout.list) changes.numPr = {};
  const indent: Attributes = {};
  const reset = layout.list === "none";
  if (layout.leftIndentPt !== undefined || reset)
    Object.assign(indent, {
      left: style.indent?.leftTwips,
      start: undefined,
      leftChars: undefined,
      startChars: undefined,
    });
  if (layout.rightIndentPt !== undefined || reset)
    Object.assign(indent, {
      right: style.indent?.rightTwips,
      end: undefined,
      rightChars: undefined,
      endChars: undefined,
    });
  if (layout.firstLinePt !== undefined || reset)
    Object.assign(indent, {
      firstLine: style.indent?.firstLineTwips,
      hanging: style.indent?.hangingTwips,
      firstLineChars: undefined,
      hangingChars: undefined,
    });
  if (Object.keys(indent).length) changes.ind = style.indent ? indent : null;
  return changes;
}

export function replaceProperties(tree: Tree, parent: Element, prior: Element | undefined, props: string) {
  if (!prior) return inside(parent, props + tree.inner(parent));
  const xml = tree.raw(parent);
  return xml.slice(0, prior.start - parent.start) + props + xml.slice(prior.end - parent.start);
}

type Run = ReturnType<typeof visibleRuns>["runs"][number];
type Range = { start: number; end: number };

function splitRun(tree: Tree, run: Run, range: Range, props: string) {
  const original = run.properties ? tree.raw(run.properties) : "";
  if (range.start <= run.start && range.end >= run.end)
    return ["", replaceProperties(tree, run.el, run.properties, props), ""];
  // One property revision cannot be copied onto several independent runs.
  if (original.includes("<w:rPrChange")) return;
  const chunks = ["", "", ""];
  let at = run.start;
  for (const { el, text } of run.parts) {
    const end = at + text.length;
    if (end <= range.start) chunks[0] += tree.raw(el);
    else if (at >= range.end) chunks[2] += tree.raw(el);
    else if (at >= range.start && end <= range.end) chunks[1] += tree.raw(el);
    else {
      if (el.tagName !== "w:t") return;
      const left = Math.max(0, range.start - at);
      const right = Math.min(text.length, range.end - at);
      const open = setXmlAttribute(el.openTag, "xml:space", "preserve");
      [text.slice(0, left), text.slice(left, right), text.slice(right)].forEach((part, i) => {
        if (part) chunks[i] += open + escapeXmlText(part) + "</w:t>";
      });
    }
    at = end;
  }
  return chunks.map((body, i) => body && inside(run.el, (i === 1 ? props : original) + body));
}

function linkText(link: string, body: string) {
  return link
    ? '<w:hyperlink r:id="' + revisionLinkId(link) + '">' + body + "</w:hyperlink>"
    : body;
}

function formatRange(
  xml: string,
  tree: Tree,
  text: string,
  range: Range,
  style: DocxTextStyle
): string | undefined {
  const visible = visibleRuns(tree);
  if (visible.text !== text || !visible.runs.length) return;
  const edits = new Map<Element, string>();
  const links = new Set<Element>();
  for (const run of visible.runs) {
    if (range.start >= run.end || range.end <= run.start) continue;
    const existing = run.properties ? tree.children(run.properties) : [];
    const changes = runChanges(style, new Set(existing.map((child) => child.tagName)));
    const props = properties(tree, run.properties, "rPr", changes);
    if (style.link === undefined && props === (run.properties ? tree.raw(run.properties) : ""))
      continue;
    const split = splitRun(tree, run, range, props);
    if (!split) return;
    if (style.link !== undefined) {
      if (run.link) {
        if (run.el.parentStart !== run.link.start) return;
        links.add(run.link);
        if (split[0]) split[0] = inside(run.link, split[0]);
        if (split[2]) split[2] = inside(run.link, split[2]);
      }
      split[1] = linkText(style.link, split[1]!);
    }
    edits.set(run.el, split.join(""));
  }
  for (const link of links) {
    const children = tree.children(link);
    if (children.some((child) => child.tagName !== "w:r")) return;
    const body = children
      .map((child) => {
        const value = edits.get(child) ?? inside(link, tree.raw(child));
        edits.delete(child);
        return value;
      })
      .join("");
    edits.set(link, body);
  }
  let result = "",
    cursor = 0;
  for (const [el, value] of [...edits].sort(([a], [b]) => a.start - b.start)) {
    result += xml.slice(cursor, el.start) + value;
    cursor = el.end;
  }
  return result + xml.slice(cursor);
}

function remapBookmarks(before: ParagraphNode, after: ParagraphNode) {
  const bookmarks = before.bookmarks;
  if (!bookmarks || before.children.length === after.children.length) return;
  let i = 0;
  const boundaries = [0];
  for (const child of before.children) {
    let length = child.type === "text" ? child.text.length : 0;
    do {
      const part = after.children[i++];
      if (part?.type === "text") length -= part.text.length;
    } while (length > 0 && i < after.children.length);
    boundaries.push(i);
  }
  return {
    bookmarks: bookmarks.map((mark) => ({
      ...mark,
      childIndex: boundaries[mark.childIndex] ?? mark.childIndex,
    })),
  };
}

export function formatSource(
  source: ParagraphNode,
  updated: ParagraphNode,
  op: Extract<DocxOp, { op: "setParagraphStyle" | "formatText" }>,
  range?: Range
): ParagraphNode | undefined {
  const xml = currentParagraphXml(source);
  if (!xml) return;
  const tree = xmlTree(xml);
  if (tree.root.tagName !== "w:p" || tree.raw(tree.root) !== xml.trim()) return;
  if (op.op === "setParagraphStyle" && updated.style) {
    const prior = tree.children(tree.root).find((el) => el.tagName === "w:pPr");
    const props = properties(
      tree,
      prior,
      "pPr",
      paragraphChanges(op, updated.style),
      updated.style.numbering
    );
    return {
      ...updated,
      sourceTextPatch: undefined,
      sourceXml: replaceProperties(tree, tree.root, prior, props),
    };
  }
  if (!range || op.op !== "formatText") return;
  const sourceXml = formatRange(xml, tree, paragraphText(source), range, op.style);
  if (!sourceXml) return;
  const runs = updated.children.filter((child) => child.type === "text");
  return {
    ...updated,
    ...remapBookmarks(source, updated),
    sourceXml,
    sourceTextPatch: undefined,
    sourceRunProvenance: provenanceOf(runs),
  };
}
