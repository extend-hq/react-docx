import {
  directChildElements,
  scanBalancedXml,
  setXmlAttribute,
  withProperties,
  writtenAlignment,
  xmlAttribute,
  type DocNode,
  type ParagraphBorderSet,
  type ParagraphIndent,
  type ParagraphNode,
  type ParagraphSpacing,
  type ParagraphStyle,
  type TextRunNode,
  type TextStyle,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import {
  finished,
  holdsOnlyRemovedRevisions,
  matchesProvenance,
  openTagOf,
  provenanceOf,
  readMarkup,
  shownText,
  startStyleComparison,
  styleKey,
  unitsOf,
  withPatchedText,
  write,
} from "./source-text";

/** Properties to set, by element name; one without markup is taken out. */
type Changes = Map<string, string | undefined>;

const same = (left: unknown, right: unknown): boolean =>
  JSON.stringify(left) === JSON.stringify(right);

function changedKeys<T extends object>(before: T | undefined, after: T | undefined): Array<keyof T & string> {
  const from = (before ?? {}) as T;
  const to = (after ?? {}) as T;
  return ([...new Set([...Object.keys(from), ...Object.keys(to)])] as Array<keyof T & string>)
    .filter((key) => !same(from[key], to[key]));
}

const HIGHLIGHTS: Array<[string, number, number, number]> = [
  ["yellow", 255, 255, 0], ["green", 0, 255, 0], ["cyan", 0, 255, 255], ["magenta", 255, 0, 255],
  ["blue", 0, 0, 255], ["red", 255, 0, 0], ["darkBlue", 0, 0, 128], ["darkCyan", 0, 128, 128],
  ["darkGreen", 0, 128, 0], ["darkMagenta", 128, 0, 128], ["darkRed", 128, 0, 0],
  ["darkYellow", 128, 128, 0], ["darkGray", 128, 128, 128], ["lightGray", 192, 192, 192],
  ["black", 0, 0, 0], ["white", 255, 255, 255],
];

/** A colour as the file writes it: six hexadecimal digits. */
function hexColor(value: string): string | undefined {
  const hex = /^#?([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(value.trim())?.[1];
  if (hex) return hex.length === 3 ? hex.replace(/./g, "$&$&") : hex;
  const parts = /^rgb\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)\s*\)$/i.exec(value.trim())?.slice(1).map(Number);
  return parts?.every((part) => part <= 255)
    ? parts.map((part) => part.toString(16).padStart(2, "0")).join("")
    : undefined;
}

/** Word highlights in sixteen colours only; any other becomes the nearest. */
function highlightName(value: string): string | undefined {
  const named = HIGHLIGHTS.find(([name]) => name.toLowerCase() === value.trim().toLowerCase());
  if (named) return named[0];
  const hex = hexColor(value);
  if (!hex) return undefined;
  const channels = [0, 2, 4].map((at) => parseInt(hex.slice(at, at + 2), 16));
  const away = (color: (typeof HIGHLIGHTS)[number]): number =>
    channels.reduce((sum, channel, index) => sum + (channel - (color[index + 1] as number)) ** 2, 0);
  return HIGHLIGHTS.reduce((best, color) => (away(color) < away(best) ? color : best))[0];
}

const halfPoints = (points: number | undefined): number | undefined =>
  points !== undefined && Number.isFinite(points) && points > 0 ? Math.round(points * 2) : undefined;

/** Word turns the complex-script twin of these on and off along with them. */
const FLAGS = new Map<string, string[]>([
  ["bold", ["w:b", "w:bCs"]],
  ["italic", ["w:i", "w:iCs"]],
  ["strike", ["w:strike"]],
  ["allCaps", ["w:caps"]],
  ["smallCaps", ["w:smallCaps"]],
]);
const FONT_SLOTS = ["Ascii", "HAnsi", "EastAsia", "Cs"] as const;
const FONT_KEY = /^(?:fontFamily|sourceFontFamily|fontHint|(?:fontFamily|fontTheme|resolvedFontFamily)(?:Ascii|HAnsi|EastAsia|Cs))$/;

/**
 * What to write for a run to look like `after` when it looks like `before`.
 * What was turned off is written as off, since the run's style may turn it on.
 * Returns nothing when something changed that is not written here.
 */
function runChanges(
  before: TextStyle | undefined,
  after: TextStyle | undefined
): Changes | undefined {
  const changes: Changes = new Map();
  const keys = changedKeys(before, after);
  for (const key of keys) {
    const flag = FLAGS.get(key);
    if (flag) {
      const on = Boolean(after?.[key]);
      if (on === Boolean(before?.[key])) continue;
      for (const name of flag) changes.set(name, on ? `<${name}/>` : `<${name} w:val="0"/>`);
      if (key === "strike" && on) changes.set("w:dstrike", undefined);
      continue;
    }
    if (FONT_KEY.test(key)) continue;
    if (key === "underline") {
      if (Boolean(before?.underline) !== Boolean(after?.underline)) {
        changes.set("w:u", `<w:u w:val="${after?.underline ? "single" : "none"}"/>`);
      }
    } else if (key === "color") {
      const color = !after?.color || after.color === "auto" ? "auto" : hexColor(after.color);
      if (!color) return undefined;
      changes.set("w:color", `<w:color w:val="${color}"/>`);
    } else if (key === "highlight") {
      const name = !after?.highlight || after.highlight === "none" ? "none" : highlightName(after.highlight);
      if (!name) return undefined;
      changes.set("w:highlight", `<w:highlight w:val="${name}"/>`);
    } else if (key === "fontSizePt" || key === "fontSizeCsPt") {
      const size = halfPoints(after?.[key]);
      if (!size && after?.[key] !== undefined) return undefined;
      const name = key === "fontSizePt" ? "w:sz" : "w:szCs";
      changes.set(name, size ? `<${name} w:val="${size}"/>` : undefined);
    } else if (key === "verticalAlign") {
      changes.set("w:vertAlign", `<w:vertAlign w:val="${after?.verticalAlign ?? "baseline"}"/>`);
    } else {
      return undefined;
    }
  }
  if (keys.some((key) => FONT_KEY.test(key))) {
    const family = after?.fontFamily;
    const held = FONT_SLOTS.some((slot) => after?.[`fontFamily${slot}`] || after?.[`fontTheme${slot}`]);
    if (!family || (held && family === before?.fontFamily)) return undefined;
    changes.set("w:rFonts", withAttributes(undefined, "w:rFonts", [
      ["w:ascii", family], ["w:hAnsi", family], ["w:cs", family],
    ]));
  }
  return changes;
}

/** The element of a paragraph's properties by that name, as written. */
export function paragraphProperty(properties: string, name: string): string | undefined {
  const scan = scanBalancedXml(properties);
  const root = scan.elements[0];
  const found = root && directChildElements(scan, root).find((child) => child.tagName === name);
  return found && properties.slice(found.start, found.end);
}

function withAttributes(
  element: string | undefined,
  name: string,
  attributes: Array<[string, string | number | undefined]>
): string | undefined {
  let tag = element ?? `<${name}/>`;
  for (const [attribute, value] of attributes) {
    tag = setXmlAttribute(tag, attribute, value === undefined ? undefined : String(value));
  }
  return /\s[\w:]+=/.test(tag) ? tag : undefined;
}

function spacingXml(
  element: string | undefined,
  before: ParagraphSpacing | undefined,
  after: ParagraphSpacing | undefined
): string | undefined {
  const attributes: Array<[string, string | number | undefined]> = [];
  for (const key of changedKeys(before, after)) {
    if (key === "lineTwips") attributes.push(["w:line", after?.lineTwips]);
    else if (key === "lineRule") attributes.push(["w:lineRule", after?.lineRule]);
    else {
      const side = key.startsWith("before") ? "before" : "after";
      const auto = after?.[`${side}AutoSpacing`];
      // Spacing counted in lines, or worked out by Word, wins over a length.
      attributes.push(
        [`w:${side}`, after?.[`${side}Twips`]],
        [`w:${side}Lines`, undefined],
        [`w:${side}Autospacing`, auto === undefined ? undefined : auto ? 1 : 0]
      );
    }
  }
  return withAttributes(element, "w:spacing", attributes);
}

function indentXml(
  element: string | undefined,
  before: ParagraphIndent | undefined,
  after: ParagraphIndent | undefined
): string | undefined {
  const attributes: Array<[string, string | number | undefined]> = [];
  const has = (name: string): boolean =>
    element !== undefined && xmlAttribute(element, name) !== undefined;
  for (const key of changedKeys(before, after)) {
    const name = key.replace(/Twips$/, "");
    // Strict files name the sides by where the text starts and ends.
    const side = name === "left" && has("w:start") ? "start" : name === "right" && has("w:end") ? "end" : name;
    // An indent counted in characters wins over a length.
    attributes.push([`w:${side}`, after?.[key]], [`w:${side}Chars`, undefined]);
  }
  return withAttributes(element, "w:ind", attributes);
}

const BORDER_SIDES = ["top", "left", "bottom", "right", "between", "bar"] as const;

function bordersXml(
  element: string | undefined,
  before: ParagraphBorderSet | undefined,
  after: ParagraphBorderSet | undefined
): string | undefined {
  const changed = new Set(changedKeys(before, after));
  const sides = BORDER_SIDES.map((side) => {
    if (!changed.has(side)) return element && paragraphProperty(element, `w:${side}`);
    const border = after?.[side];
    if (!border) return undefined;
    const color = border.color && border.color !== "auto" ? hexColor(border.color) : "auto";
    return withAttributes(undefined, `w:${side}`, [
      ["w:val", border.type],
      ["w:sz", border.sizeEighthPt],
      ["w:space", border.spacePt],
      ["w:color", color ?? "auto"],
      ["w:shadow", border.shadow ? 1 : undefined],
      ["w:frame", border.frame ? 1 : undefined],
    ]);
  }).filter(Boolean);
  return sides.length > 0 ? `<w:pBdr>${sides.join("")}</w:pBdr>` : undefined;
}

/** Follow from the paragraph's style, and are read back from it. */
const FROM_STYLE = new Set<string>(["styleName", "generatedHeadingStyle"]);
const FROM_NEW_STYLE = /^(?:headingLevel|(?:source\w*)?[tT]extAlignment)$/;

/** What to write for a paragraph's properties to say what `after` does. */
function paragraphChanges(
  before: ParagraphStyle | undefined,
  after: ParagraphStyle | undefined,
  properties: string
): Changes | undefined {
  const changes: Changes = new Map();
  const keys = changedKeys(before, after).filter((key) => !FROM_STYLE.has(key));
  const restyled = keys.includes("styleId");
  for (const key of keys) {
    if (key === "styleId") {
      changes.set("w:pStyle", after?.styleId && setXmlAttribute("<w:pStyle/>", "w:val", after.styleId));
      changes.set("w:outlineLvl", undefined);
    } else if (restyled && FROM_NEW_STYLE.test(key)) {
      continue;
    } else if (key === "headingLevel") {
      changes.set("w:outlineLvl", after?.headingLevel && `<w:outlineLvl w:val="${after.headingLevel - 1}"/>`);
    } else if (key === "align") {
      changes.set("w:jc", after?.align && `<w:jc w:val="${writtenAlignment(after)}"/>`);
    } else if (key === "spacing") {
      changes.set("w:spacing", spacingXml(paragraphProperty(properties, "w:spacing"), before?.spacing, after?.spacing));
    } else if (key === "indent") {
      changes.set("w:ind", indentXml(paragraphProperty(properties, "w:ind"), before?.indent, after?.indent));
    } else if (key === "borders") {
      changes.set("w:pBdr", bordersXml(paragraphProperty(properties, "w:pBdr"), before?.borders, after?.borders));
    } else if (key === "numbering") {
      const numbering = after?.numbering;
      changes.set("w:numPr", numbering
        ? `<w:numPr><w:ilvl w:val="${numbering.ilvl}"/><w:numId w:val="${numbering.numId}"/></w:numPr>`
        : '<w:numPr><w:numId w:val="0"/></w:numPr>');
      // The list's own indent goes with the list. The paragraph stays where
      // it is seen, so the indent becomes its own.
      if (!numbering && after?.indent && !keys.includes("indent")) {
        changes.set("w:ind", indentXml(paragraphProperty(properties, "w:ind"), undefined, after.indent));
      }
    } else {
      return undefined;
    }
  }
  return changes;
}

function withParagraphChanges(
  xml: string,
  before: ParagraphStyle | undefined,
  after: ParagraphStyle | undefined
): string | undefined {
  const scan = scanBalancedXml(xml);
  const root = scan.elements[0];
  if (scan.malformed || root?.tagName !== "w:p") return undefined;
  const held = directChildElements(scan, root).find((child) => child.tagName === "w:pPr");
  const properties = held ? xml.slice(held.start, held.end) : "";
  const changes = paragraphChanges(before, after, properties);
  const next = changes && withProperties(properties, "w:pPr", changes);
  if (next === undefined) return undefined;
  if (held) return xml.slice(0, held.start) + next + xml.slice(held.end);
  return root.selfClosing
    ? `${xml.slice(0, root.start)}${openTagOf(root)}${next}</w:p>${xml.slice(root.end)}`
    : xml.slice(0, root.openEnd) + next + xml.slice(root.openEnd);
}

/** Text of one formatting, and what has to be written for it to have it. */
interface Stretch {
  text: string;
  style?: TextStyle;
  changes: Changes;
}

/** The styles of the text from one offset to another. */
function stretchesOf(
  child: TextRunNode,
  start: number,
  after: Array<{ start: number; end: number; run: TextRunNode }>
): Stretch[] | undefined {
  const end = start + child.text.length;
  const stretches: Stretch[] = [];
  let at = start;
  for (const { run, ...range } of after) {
    if (range.end <= start || range.start >= end) continue;
    if (range.start > at || run.link !== child.link) return undefined;
    const until = Math.min(range.end, end);
    const text = child.text.slice(at - start, until - start);
    const last = stretches[stretches.length - 1];
    if (last && styleKey(last.style) === styleKey(run.style)) {
      last.text += text;
    } else {
      const changes = runChanges(child.style, run.style);
      if (!changes) return undefined;
      stretches.push({ text, style: run.style, changes });
    }
    at = until;
  }
  return at === end ? stretches : undefined;
}

const sameChanges = (left: Changes, right: Changes): boolean => same([...left], [...right]);

/** Reserve existing IDs across the story only if a tracked run actually splits. */
export function createRevisionIdAllocator(nodes: readonly DocNode[]): () => string {
  let used: Set<number> | undefined;
  let next = 0;
  function collect(node: DocNode): void {
    const xml = node.sourceXml;
    if (!xml && node.type === "table") {
      for (const row of node.rows) for (const cell of row.cells) cell.nodes.forEach(collect);
    }
    if (!xml?.includes("w:id")) return;
    for (const element of scanBalancedXml(xml).elements) {
      if (!element.openTag.includes("w:id")) continue;
      const id = xmlAttribute(element.openTag, "w:id");
      if (id !== undefined) used!.add(Number(id));
    }
  }
  return () => {
    if (!used) {
      used = new Set();
      nodes.forEach(collect);
    }
    while (used.has(next)) next++;
    return String(next++);
  };
}

/** Formats a paragraph's text by writing into the runs that hold it. */
function formatRuns(
  source: ParagraphNode,
  after: ParagraphNode,
  nextRevisionId: () => string
): ParagraphNode | undefined {
  const xml = source.sourceXml!;
  const text = source.children.map(shownText).join("");
  if (after.children.map(shownText).join("") !== text) return undefined;

  const targets: Array<{ start: number; end: number; run: TextRunNode }> = [];
  let offset = 0;
  for (const child of after.children) {
    const start = offset;
    offset += shownText(child).length;
    if (child.type === "text" && child.text) targets.push({ start, end: offset, run: child });
  }
  const stretches: Array<Stretch[] | undefined> = [];
  offset = 0;
  for (const child of source.children) {
    const start = offset;
    offset += shownText(child).length;
    if (child.type !== "text" || !child.text) {
      stretches.push(undefined);
      continue;
    }
    const found = stretchesOf(child, start, targets);
    if (!found) return undefined;
    stretches.push(found);
  }
  const empties = (paragraph: ParagraphNode): TextRunNode[] =>
    paragraph.children.filter((child): child is TextRunNode => child.type === "text" && !child.text);
  const [emptyBefore, emptyAfter] = [empties(source), empties(after)];
  const restyledEmpty = emptyBefore.length === emptyAfter.length &&
    emptyBefore.some((run, index) => !same(run.style, emptyAfter[index]!.style));
  if (emptyAfter.length > emptyBefore.length) return undefined;
  if (!restyledEmpty && stretches.every((held) =>
    !held || (held.length === 1 && held[0]!.changes.size === 0))) {
    // Nothing to write; the text may still be held with other words for it.
    const children = source.children.map((child, index) => {
      const only = stretches[index]?.[0];
      return only && !same((child as TextRunNode).style, only.style) ? { ...child, style: only.style } : child;
    }) as ParagraphNode["children"];
    return children.every((child, index) => child === source.children[index])
      ? source
      : {
          ...source,
          children,
          sourceRunProvenance: source.sourceRunProvenance &&
            provenanceOf(children.filter((child) => child.type === "text")),
        };
  }

  if (!holdsOnlyRemovedRevisions(source) || !matchesProvenance(source) ||
      source.children.some((child) => child.type === "text" && child.fieldInstruction !== undefined)) {
    return undefined;
  }
  const markup = readMarkup(xml, source.children, true);
  const units = markup && unitsOf(markup, source.children);
  if (!markup || !units) return undefined;
  const scan = scanBalancedXml(xml);
  const edits: Array<{ start: number; end: number; xml: string }> = [];

  if (restyledEmpty) {
    // The caret in a paragraph without text: the run is there for the
    // formatting of what is typed next.
    if (source.children.length !== 1) return undefined;
    const style = emptyAfter[0]!.style;
    const mark = same(style, after.paragraphMarkStyle);
    const changes = mark ? new Map() : runChanges(emptyBefore[0]!.style, style);
    if (!changes || markup.textElements.length > 1) return undefined;
    const held = markup.textElements[0]?.run;
    const run = held && scan.elements.find((element) => element.start === held.start);
    if (changes.size > 0 && run) {
      const properties = directChildElements(scan, run).find((child) => child.tagName === "w:rPr");
      const next = withProperties(properties ? xml.slice(properties.start, properties.end) : "", "w:rPr", changes);
      if (next === undefined) return undefined;
      edits.push({ start: properties?.start ?? run.openEnd, end: properties?.end ?? run.openEnd, xml: next });
    } else if (changes.size > 0) {
      const properties = withProperties(markup.markProperties, "w:rPr", changes);
      if (properties === undefined) return undefined;
      const { root } = markup;
      const added = `<w:r>${properties}<w:t/></w:r>`;
      edits.push(root.selfClosing
        ? { start: root.start, end: root.end, xml: `${openTagOf(root)}${added}</w:p>` }
        : { start: root.closeStart, end: root.closeStart, xml: added });
    }
    return finished(source, markup, units, replaced(xml, edits),
      [{ ...emptyBefore[0]!, style }], text);
  }

  // What each piece of a run's content becomes, by where it starts.
  const pieces = new Map<number, Stretch[]>();
  const runs = new Set<number>();
  for (const [index, held] of stretches.entries()) {
    if (!held) continue;
    const element = units[index]!.piece?.element;
    if (!element || (element.parentStart === undefined)) return undefined;
    pieces.set(element.start, held);
    if (held.some((stretch) => stretch.changes.size > 0)) runs.add(element.parentStart);
  }
  for (const run of scan.elements) {
    if (!runs.has(run.start) || run.tagName !== "w:r") continue;
    const content = directChildElements(scan, run);
    const properties = content.find((child) => child.tagName === "w:rPr");
    const written = properties ? xml.slice(properties.start, properties.end) : "";
    const parts: Array<{ changes?: Changes; xml: string }> = [];
    for (const child of content) {
      if (child === properties) continue;
      const held = pieces.get(child.start);
      if (!held || held.length === 1) {
        parts.push({ changes: held?.[0]!.changes, xml: xml.slice(child.start, child.end) });
        continue;
      }
      held.forEach((stretch, index) => parts.push({
        changes: stretch.changes,
        xml: write([{ kind: "text", text: stretch.text }], index === 0 ? openTagOf(child) : "<w:t>"),
      }));
    }
    // A run is cut only where the formatting changes. What is not text goes
    // with the text before it.
    const groups: Array<{ changes: Changes; xml: string }> = [];
    let changes = parts.find((part) => part.changes)!.changes!;
    for (const part of parts) {
      changes = part.changes ?? changes;
      const last = groups[groups.length - 1];
      if (last && sameChanges(last.changes, changes)) last.xml += part.xml;
      else groups.push({ changes, xml: part.xml });
    }
    const revision = groups.length > 1 && properties &&
      directChildElements(scan, properties).find((child) => child.tagName === "w:rPrChange");
    const formatted = groups.map((group, index) => {
      // The first piece keeps its ID. Each additional piece retains the same history.
      if (index > 0 && revision) {
        const open = setXmlAttribute(revision.openTag, "w:id", nextRevisionId());
        group.changes.set("w:rPrChange", open + xml.slice(revision.openEnd, revision.end));
      }
      return withProperties(written, "w:rPr", group.changes);
    });
    if (formatted.some((value) => value === undefined)) return undefined;
    if (groups.length === 1) {
      edits.push({
        start: properties?.start ?? run.openEnd,
        end: properties?.end ?? run.openEnd,
        xml: formatted[0]!,
      });
    } else {
      edits.push({
        start: run.start,
        end: run.end,
        xml: groups.map((group, index) => `${run.openTag}${formatted[index]}${group.xml}</w:r>`).join(""),
      });
    }
  }
  const children = source.children.flatMap((child, index): ParagraphNode["children"] => {
    const held = stretches[index];
    if (!held || child.type !== "text") return [child];
    return held.map((stretch) => ({ ...child, text: stretch.text, style: stretch.style }));
  });
  return finished(source, markup, units, replaced(xml, edits), children, text);
}

function replaced(xml: string, edits: Array<{ start: number; end: number; xml: string }>): string {
  let next = xml;
  for (const edit of [...edits].sort((a, b) => b.start - a.start)) {
    next = next.slice(0, edit.start) + edit.xml + next.slice(edit.end);
  }
  return next;
}

/**
 * Gives a paragraph the formatting of `after` by changing only the properties
 * of its original markup, so that everything the document model does not hold
 * is saved as the file had it: bookmarks, fields, comment anchors, tracked
 * changes, the direction of the text.
 *
 * `after` is the same paragraph with other styles on its text or on itself;
 * its text may be cut into runs in any way. The result has one run for each
 * piece of the new markup. Returns nothing when something else changed, or a
 * property that is not written here, and the paragraph has to be written out
 * afresh.
 */
export function formatParagraphSource(
  before: ParagraphNode,
  after: ParagraphNode,
  nextRevisionId = createRevisionIdAllocator([before])
): ParagraphNode | undefined {
  if (!before.sourceXml || before.commentRanges?.length) return undefined;
  startStyleComparison();
  let source = before;
  if (before.sourceTextPatch) {
    const patched = before.children.every((child) => child.type === "text" && !child.noteReference)
      ? withPatchedText(before.sourceXml, before.children as TextRunNode[])
      : undefined;
    if (!patched || !matchesProvenance(before)) return undefined;
    source = {
      ...before,
      children: patched.runs,
      sourceXml: patched.xml,
      sourceTextPatch: undefined,
      sourceRunProvenance: provenanceOf(patched.runs),
    };
  }
  const formatted = formatRuns(source, after, nextRevisionId);
  const xml = formatted && withParagraphChanges(formatted.sourceXml!, before.style, after.style);
  if (!xml) return undefined;
  return {
    ...formatted,
    sourceXml: xml,
    style: after.style,
    paragraphMarkStyle: after.paragraphMarkStyle,
    sourceParagraphMarkStyle: after.sourceParagraphMarkStyle,
  };
}

/** The element that sets each part of a run's look. */
const SET_BY: Record<string, string> = {
  bold: "w:b", italic: "w:i", underline: "w:u", strike: "w:strike", allCaps: "w:caps", smallCaps: "w:smallCaps",
  color: "w:color", highlight: "w:highlight", backgroundColor: "w:shd", fontSizePt: "w:sz", fontSizeCsPt: "w:szCs",
  characterSpacingTwips: "w:spacing", characterScalePercent: "w:w", kerningMinFontSizePt: "w:kern",
  verticalAlign: "w:vertAlign", runBorder: "w:bdr",
};

/**
 * The paragraph with its text as it looks in another paragraph style: what a
 * run took from the old style it now takes from the new one, and what the run
 * or its character style sets stays. Nothing about the text itself changes,
 * so its markup says the same as before. Without markup it is not known which
 * is which, and the paragraph is returned as it is.
 */
export function withTextInParagraphStyle(
  paragraph: ParagraphNode,
  before: TextStyle | undefined,
  after: TextStyle | undefined
): ParagraphNode {
  const defaults = paragraph.sourceParagraphMarkFormatting?.defaultStyle;
  const xml = paragraph.sourceXml;
  startStyleComparison();
  if (!xml || !defaults || paragraph.sourceTextPatch || !matchesProvenance(paragraph)) return paragraph;
  const markup = readMarkup(xml, paragraph.children, true);
  const units = markup && unitsOf(markup, paragraph.children);
  if (!units) return paragraph;
  const inherited = (style: TextStyle | undefined): Record<string, unknown> => {
    const base: Record<string, unknown> = { ...defaults };
    // A font named by the style replaces the theme font of the defaults.
    for (const slot of FONT_SLOTS) {
      if (style?.[`fontFamily${slot}`] || style?.[`fontTheme${slot}`]) {
        for (const key of ["fontFamily", "fontTheme", "resolvedFontFamily"]) delete base[key + slot];
      }
    }
    return { ...base, ...style };
  };
  const [from, to] = [inherited(before), inherited(after)];
  const keys = [...new Set([...Object.keys(from), ...Object.keys(to)])]
    .filter((key) => !same(from[key], to[key]));
  const children = units.map(({ child, piece }) => {
    if (child.type !== "text" || !piece) return child;
    const properties = markup!.runProperties.get(piece.element.parentStart!) ?? "";
    const style: Record<string, unknown> = { ...child.style };
    for (const key of keys) {
      const element = FONT_KEY.test(key) ? "w:rFonts" : SET_BY[key];
      if (!element || new RegExp(`<${element}[\\s/>]`).test(properties)) continue;
      // Set by the run's character style.
      if (!same(style[key] || undefined, from[key] || undefined)) continue;
      if (to[key] === undefined) delete style[key];
      else style[key] = to[key];
    }
    return { ...child, style: style as TextStyle };
  });
  return {
    ...paragraph,
    children,
    sourceRunProvenance: paragraph.sourceRunProvenance &&
      provenanceOf(children.filter((child) => child.type === "text")),
  };
}
