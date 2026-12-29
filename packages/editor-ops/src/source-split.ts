/**
 * Cuts a paragraph's original markup in two, and puts two back together, so
 * that Enter and joining keep what the document model does not hold: bookmarks,
 * fields, comment anchors, tracked changes, a section break.
 *
 * Every function returns nothing when it is not sure, and the caller falls back
 * on writing the paragraph out afresh.
 */
import type {
  ParagraphChildNode,
  ParagraphNode,
  TextRunNode,
  TextStyle,
} from "@extend-ai/react-docx-doc-model";
import {
  decodeXmlText,
  escapeXmlText,
  scanBalancedXml,
  setXmlAttribute,
  withProperties,
  xmlAttribute,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import { formatParagraphSource } from "./source-format";
import {
  bookmarkPlaces,
  isPlainControlProperty,
  matchesProvenance,
  openTagOf,
  provenanceOf,
  readMarkup,
  shownText,
  startStyleComparison,
  unitsOf,
  withPatchedText,
  write,
  type Markup,
  type Unit,
} from "./source-text";

/** Removed markup, of which only what reaches out of it is kept. */
export interface DroppedSource {
  xml: string;
  /**
   * Set for what was selected in the paragraph the caret stays in: the editor
   * keeps the pictures and controls of that paragraph.
   */
  anchors?: ParagraphChildNode[];
}

/** Marks of where something begins, which belong to the text that follows. */
const START_MARKS = /^w:(?:bookmarkStart|commentRangeStart|permStart|moveFromRangeStart|moveToRangeStart|customXml(?:Ins|Del|MoveFrom|MoveTo)RangeStart)$/;
/** Marks of where something ends, which belong to the text before. */
const END_MARKS = /^w:(?:bookmarkEnd|commentRangeEnd|permEnd|moveFromRangeEnd|moveToRangeEnd|customXml(?:Ins|Del|MoveFrom|MoveTo)RangeEnd)$/;
const PROPERTIES = new Set(["w:pPr", "w:rPr", "w:sdtPr", "w:sdtEndPr", "w:smartTagPr", "w:customXmlPr"]);
/** Wrappers of runs that are simply closed and opened again around a cut. */
const WRAPPERS = new Set(["w:hyperlink", "w:smartTag", "w:customXml", "w:dir", "w:bdo"]);
const REVISIONS = new Set(["w:ins", "w:moveTo"]);
const OBJECTS = new Set(["w:drawing", "w:pict", "w:object", "m:oMath", "m:oMathPara", "mc:AlternateContent"]);
/** A control with one of these would have Word write over what is cut off it. */
const BOUND_CONTROL = /^(?:w:showingPlcHdr|w:dataBinding|w15:dataBinding|w:lock)$/;
/** Revisions of the paragraph mark, which stay with the mark. */
const MARK_REVISIONS = new Map(
  ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"].map((name) => [name, undefined])
);

interface Tree {
  byStart: Map<number, XmlElementRange>;
  children: (element: XmlElementRange) => XmlElementRange[];
}

function treeOf(xml: string): Tree | undefined {
  const scan = scanBalancedXml(xml);
  if (scan.malformed) return undefined;
  const byStart = new Map<number, XmlElementRange>();
  const held = new Map<number, XmlElementRange[]>();
  for (const element of scan.elements) {
    byStart.set(element.start, element);
    if (element.parentStart === undefined) continue;
    const siblings = held.get(element.parentStart);
    if (siblings) siblings.push(element);
    else held.set(element.parentStart, [element]);
  }
  return { byStart, children: (element) => held.get(element.start) ?? [] };
}

const slice = (xml: string, element: XmlElementRange | undefined): string =>
  element ? xml.slice(element.start, element.end) : "";

/** A paragraph's markup as read for cutting it. */
interface Read {
  source: ParagraphNode;
  xml: string;
  tree: Tree;
  /** The paragraph element, as all other elements here from `tree`. */
  root: XmlElementRange;
  markup: Markup;
  units: Unit[];
  /** Where each unit's text starts and ends in the paragraph's text. */
  starts: number[];
  ends: number[];
  text: string;
  pPr: string;
  /** Where the content after the paragraph properties starts. */
  content: number;
}

function read(source: ParagraphNode): Read | undefined {
  startStyleComparison();
  if (!source.sourceXml || source.commentRanges?.length || !matchesProvenance(source)) {
    return undefined;
  }
  let xml = source.sourceXml;
  let children = source.children;
  if (source.sourceTextPatch) {
    const patched = children.every((child) => child.type === "text" && !child.noteReference)
      ? withPatchedText(xml, children as TextRunNode[])
      : undefined;
    if (!patched) return undefined;
    xml = patched.xml;
    children = patched.runs;
  }
  const markup = readMarkup(xml, children, true);
  const found = markup && unitsOf(markup, children);
  const tree = found && treeOf(xml);
  if (!markup || !found || !tree) return undefined;
  const units = found.map(({ child, piece }) => ({
    child,
    piece: piece && { ...piece, element: tree.byStart.get(piece.element.start)! },
  }));
  const starts: number[] = [];
  const ends: number[] = [];
  let text = "";
  for (const { child } of units) {
    starts.push(text.length);
    text += shownText(child);
    ends.push(text.length);
  }
  const root = tree.byStart.get(markup.root.start)!;
  const properties = tree.children(root).find((child) => child.tagName === "w:pPr");
  return {
    source: { ...source, children, sourceXml: xml, sourceTextPatch: undefined },
    xml,
    tree,
    root,
    markup,
    units,
    starts,
    ends,
    text,
    pPr: slice(xml, properties),
    content: properties?.end ?? root.openEnd,
  };
}

/** A place between two elements: before the child at `index` of `container`. */
interface Between {
  container: XmlElementRange;
  index: number;
}

function parentOf(read: Read, element: XmlElementRange): XmlElementRange {
  return read.tree.byStart.get(element.parentStart!)!;
}

function beside(read: Read, element: XmlElementRange, after = 0): Between {
  const container = parentOf(read, element);
  return { container, index: read.tree.children(container).indexOf(element) + after };
}

/** A run that holds only the given kind of field character, or a comment's mark. */
function marksOnly(read: Read, element: XmlElementRange, ends: boolean): boolean {
  if (element.tagName === "w:fldChar") {
    return (xmlAttribute(element.openTag, "w:fldCharType") === "end") === ends;
  }
  if (element.tagName === "w:instrText") return !ends;
  if (element.tagName === "w:commentReference") return ends;
  if (element.tagName !== "w:r") return false;
  const held = read.tree.children(element).filter((child) => child.tagName !== "w:rPr");
  return held.length > 0 && held.every((child) => marksOnly(read, child, ends));
}

/** Where the properties of an element stop and its content starts. */
function firstContent(read: Read, container: XmlElementRange): number {
  const children = read.tree.children(container);
  let index = 0;
  while (index < children.length && PROPERTIES.has(children[index]!.tagName)) index += 1;
  return index;
}

/** Moves a place back over what belongs to the text after it, and out of what starts there. */
function beforeStartMarks(read: Read, { container, index }: Between): Between {
  for (;;) {
    const previous = read.tree.children(container)[index - 1];
    if (previous && (START_MARKS.test(previous.tagName) || marksOnly(read, previous, false))) {
      index -= 1;
    } else if (container !== read.root && index <= firstContent(read, container)) {
      ({ container, index } = beside(read, container));
    } else {
      return { container, index };
    }
  }
}

/** Moves a place on over what belongs to the text before it, and out of what ends there. */
function afterEndMarks(read: Read, { container, index }: Between): Between {
  for (;;) {
    const next = read.tree.children(container)[index];
    if (next && (END_MARKS.test(next.tagName) || marksOnly(read, next, true))) {
      index += 1;
    } else if (container !== read.root && !next) {
      ({ container, index } = beside(read, container, 1));
    } else {
      return { container, index };
    }
  }
}

const positionOf = (read: Read, { container, index }: Between): number =>
  read.tree.children(container)[index]?.start ?? container.closeStart;

/** The begin of the outermost field whose instruction a position is inside. */
function instructionAt(read: Read, position: number): XmlElementRange | undefined {
  const open: Array<{ begin: XmlElementRange; separate?: number }> = [];
  let found: XmlElementRange | undefined;
  for (const element of read.tree.byStart.values()) {
    if (element.tagName !== "w:fldChar") continue;
    const type = xmlAttribute(element.openTag, "w:fldCharType");
    if (type === "begin") {
      open.push({ begin: element });
      continue;
    }
    const field = open[open.length - 1];
    if (!field) continue;
    if (field.separate === undefined) {
      field.separate = element.start;
      if (field.begin.start < position && position <= element.start &&
          (!found || field.begin.start < found.start)) {
        found = field.begin;
      }
    }
    if (type === "end") open.pop();
  }
  return found;
}

/** Where to cut: between two elements, or inside a text element. */
type Cut =
  | { at: Between; position: number }
  | { text: XmlElementRange; length: number; unit: number; position: number };

/**
 * The place in the markup for an offset in the paragraph's text. Content that
 * takes up no text stays before the cut, unless the cut is the end of something
 * selected (`selectionEnd`), where it stays after it.
 */
function cutAt(read: Read, offset: number, selectionEnd: boolean): { cut: Cut; offset: number } | undefined {
  const { units, starts, ends, root } = read;
  offset = Math.max(0, Math.min(offset, read.text.length));
  const inside = units.findIndex((_unit, index) => starts[index]! < offset && offset < ends[index]!);
  if (inside >= 0) {
    const piece = units[inside]!.piece;
    if (piece?.kind === "text") {
      let length = offset - starts[inside]!;
      // Never between the two halves of one character.
      const code = shownText(units[inside]!.child).charCodeAt(length);
      if (code >= 0xdc00 && code <= 0xdfff) length -= 1;
      if (length > 0) {
        return {
          cut: { text: piece.element, length, unit: inside, position: piece.element.start },
          offset: starts[inside]! + length,
        };
      }
      offset = starts[inside]!;
    } else {
      // A control is not cut: it stays before.
      offset = ends[inside]!;
    }
  }

  const rootChildren = read.tree.children(root);
  const contentStart: Between = { container: root, index: firstContent(read, root) };
  const hasText = (index: number): boolean => ends[index]! > starts[index]!;
  let at: Between;
  if (selectionEnd) {
    const previous = units.reduce((found, _unit, index) =>
      hasText(index) && ends[index]! <= offset ? index : found, -1);
    const element = units[previous]?.piece?.element;
    if (previous < 0 || !element) {
      at = contentStart;
    } else {
      const child = units[previous]!.child;
      const end = child.type === "form-field" ? element.start + (child.sourceXml?.length ?? 0) : element.end;
      let last = element;
      while (last.parentStart !== element.parentStart) last = parentOf(read, last);
      const siblings = read.tree.children(parentOf(read, element));
      for (const sibling of siblings) if (sibling.start >= element.start && sibling.start < end) last = sibling;
      at = afterEndMarks(read, beside(read, last, 1));
    }
  } else if (offset === 0) {
    // Everything goes on, except pictures the editor shows before the caret.
    at = contentStart;
    const firstText = units.findIndex((_unit, index) => hasText(index));
    const leading = firstText < 0 ? units : units.slice(0, firstText);
    if (leading.some(({ child }) => child.type === "image")) {
      const before = units[firstText]?.piece?.element.start ?? root.end;
      const object = [...read.tree.byStart.values()]
        .filter((element) => OBJECTS.has(element.tagName) && element.end <= before)
        .pop();
      if (object) at = afterEndMarks(read, beside(read, object, 1));
    }
  } else {
    const next = units.findIndex((_unit, index) => hasText(index) && starts[index]! >= offset);
    const element = units[next]?.piece?.element;
    if (next >= 0 && !element) return undefined;
    at = element
      ? beforeStartMarks(read, beside(read, element))
      : { container: root, index: rootChildren.length };
  }
  const instruction = instructionAt(read, positionOf(read, at));
  if (instruction) {
    if (selectionEnd) return undefined;
    at = beforeStartMarks(read, beside(read, instruction));
  }
  return { cut: { at, position: positionOf(read, at) }, offset };
}

/** The element and those around it, up to the paragraph. */
function pathOf(read: Read, element: XmlElementRange): XmlElementRange[] {
  const path = [element];
  while (path[0] !== read.root) path.unshift(parentOf(read, path[0]!));
  return path;
}

/**
 * A simple field cannot go on into a second paragraph. This writes it the long
 * way, which can.
 */
function writtenOut(read: Read, simple: XmlElementRange): string {
  const { xml, tree } = read;
  const children = tree.children(simple);
  const data = children.find((child) => child.tagName === "w:fldData");
  const flags = ["w:dirty", "w:fldLock"].map((name) => {
    const value = xmlAttribute(simple.openTag, name);
    return value === undefined ? "" : ` ${name}="${escapeXmlText(value)}"`;
  }).join("");
  const begin = data
    ? `<w:fldChar w:fldCharType="begin"${flags}>${slice(xml, data)}</w:fldChar>`
    : `<w:fldChar w:fldCharType="begin"${flags}/>`;
  const instruction = escapeXmlText(xmlAttribute(simple.openTag, "w:instr") ?? "");
  const content = children.filter((child) => child !== data).map((child) => slice(xml, child)).join("");
  return xml.slice(0, simple.start) +
    `<w:r>${begin}</w:r><w:r><w:instrText xml:space="preserve">${instruction}</w:instrText></w:r>` +
    `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${content}<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
    xml.slice(simple.end);
}

function renumbered(openTag: string, nextRevisionId: () => string): string {
  return setXmlAttribute(openTag, "w:id", nextRevisionId());
}

/** The run properties for a second run: a record of a change needs its own ID. */
function copiedProperties(read: Read, properties: XmlElementRange, nextRevisionId: () => string): string {
  const { xml, tree } = read;
  const change = tree.children(properties).find((child) => child.tagName === "w:rPrChange");
  if (!change) return slice(xml, properties);
  return xml.slice(properties.start, change.start) +
    renumbered(change.openTag, nextRevisionId) +
    xml.slice(change.openEnd, properties.end);
}

/**
 * The two halves of an element the cut goes through. A half without content is
 * left out.
 */
function halves(
  read: Read,
  cut: Cut,
  path: XmlElementRange[],
  depth: number,
  nextRevisionId: () => string
): [string, string] | undefined {
  const { xml, tree } = read;
  const element = path[depth]!;
  if ("text" in cut && element === cut.text) {
    const written = element.selfClosing ? "" : xml.slice(element.openEnd, element.closeStart);
    const value = decodeXmlText(written.replace(/\r\n?|\n/g, " "));
    const open = openTagOf(element);
    return [
      write([{ kind: "text", text: value.slice(0, cut.length) }], open),
      write([{ kind: "text", text: value.slice(cut.length) }], open),
    ];
  }
  const inner = divide(read, cut, path, depth, nextRevisionId);
  if (!inner) return undefined;
  const [before, after] = inner;
  const properties = tree.children(element).filter((child) => PROPERTIES.has(child.tagName));
  const written = properties.map((child) => slice(xml, child)).join("");
  const open = openTagOf(element);
  const close = `</${element.tagName}>`;
  const whole = (tag: string, content: string): string => `${tag}${content}${close}`;
  if (element.tagName === "w:r") {
    const held = properties.find((child) => child.tagName === "w:rPr");
    const copy = held ? copiedProperties(read, held, nextRevisionId) : "";
    return [
      before === written ? "" : whole(open, before),
      after ? whole(open, copy + after) : "",
    ];
  }
  if (WRAPPERS.has(element.tagName)) return [whole(open, before), whole(open, written + after)];
  if (REVISIONS.has(element.tagName)) {
    return [whole(open, before), whole(renumbered(open, nextRevisionId), after)];
  }
  // A content control cannot go on into a second paragraph. It stays on the
  // first, and what follows the cut is ordinary text.
  if (element.tagName === "w:sdtContent") return [whole(open, before), after];
  if (element.tagName === "w:sdt") {
    const control = properties.find((child) => child.tagName === "w:sdtPr");
    let kept = before;
    if (control && tree.children(control).some((child) =>
      BOUND_CONTROL.test(child.tagName) && !isPlainControlProperty(child))) {
      const stays = tree.children(control).filter(isPlainControlProperty)
        .map((child) => slice(xml, child)).join("");
      kept = before.replace(slice(xml, control), () => `${control.openTag}${stays}</w:sdtPr>`);
    }
    return [whole(open, kept), after];
  }
  return undefined;
}

/**
 * What an element holds on either side of the cut. The properties of the
 * element are in the first half.
 */
function divide(
  read: Read,
  cut: Cut,
  path: XmlElementRange[],
  depth: number,
  nextRevisionId: () => string
): [string, string] | undefined {
  const { xml } = read;
  const element = path[depth]!;
  const from = element === read.root ? read.content : element.openEnd;
  const child = path[depth + 1];
  if (!child) {
    const { position } = cut;
    return [xml.slice(from, position), xml.slice(position, element.closeStart)];
  }
  const parts = halves(read, cut, path, depth + 1, nextRevisionId);
  return parts && [
    xml.slice(from, child.start) + parts[0],
    parts[1] + xml.slice(child.end, element.closeStart),
  ];
}

const isBlank = (paragraph: ParagraphNode): boolean =>
  paragraph.children.every((child) => child.type === "text" && !child.text && !child.noteReference);

/** Children without the empty runs that only mark where the caret would be. */
const filled = (children: ParagraphChildNode[]): ParagraphChildNode[] =>
  children.filter((child) => child.type !== "text" || child.text !== "" || child.noteReference !== undefined);

function paragraphXml(openTag: string, content: string): string {
  return content ? `${openTag}${content}</w:p>` : openTag.replace(/\s*>$/, "/>");
}

/**
 * The paragraph with new markup, as a fresh read of that would give it. Returns
 * nothing when the markup does not say what the children do.
 */
function rewritten(
  paragraph: ParagraphNode,
  xml: string,
  children: ParagraphChildNode[]
): ParagraphNode | undefined {
  const markup = readMarkup(xml, children, true);
  const units = markup && unitsOf(markup, children);
  if (!markup || !units) return undefined;
  const places = bookmarkPlaces(markup, units);
  return {
    ...paragraph,
    children,
    sourceXml: xml,
    sourceTextPatch: undefined,
    sourceRunProvenance: provenanceOf(children.filter((child) => child.type === "text")),
    bookmarks: paragraph.bookmarks && markup.bookmarks.map((start, index) => ({
      name: xmlAttribute(xml.slice(start, xml.indexOf(">", start) + 1), "w:name")!,
      childIndex: places[index]!,
    })),
  };
}

/** The units that are text of the paragraph, in order. */
const textUnits = (units: Unit[]): Unit[] => units.filter(({ child, piece }) =>
  piece && child.type === "text" && child.text !== "" && !child.noteReference);

/**
 * The run a new empty run takes its formatting from: the text next to it, or
 * the paragraph mark when there is none or the text is that of a link. A record
 * of a change stays behind.
 */
function formattingFor(found: Read, like: Unit | undefined): { look: string; style: TextStyle | undefined } {
  const element = like?.piece?.element;
  const taken = element && !pathOf(found, element).some((held) => held.tagName === "w:hyperlink")
    ? element
    : undefined;
  const written = taken
    ? found.markup.runProperties.get(taken.parentStart!) ?? ""
    : found.markup.markProperties;
  const style = taken ? (like!.child as TextRunNode).style : found.source.paragraphMarkStyle;
  return {
    look: withProperties(written, "w:rPr", MARK_REVISIONS) ?? "",
    style: style && { ...style },
  };
}

export interface SplitOptions {
  /** The cut ends a selection: content there without text goes second. */
  selectionEnd?: boolean;
  /**
   * Whether the second half is the paragraph as it was, so that the record of
   * a change to its properties stays with it. Otherwise the first half does.
   * Unless given, this is so when the cut is at the start.
   */
  secondIsOriginal?: boolean;
}

/**
 * The paragraph cut at an offset in its text, as the markup of both halves. The
 * paragraph mark, with its section break, stays with the second.
 */
export function splitParagraphSource(
  source: ParagraphNode,
  offset: number,
  nextRevisionId: () => string,
  options: SplitOptions = {}
): [ParagraphNode, ParagraphNode] | undefined {
  const found = read(source);
  const place = found && cutAt(found, offset, options.selectionEnd === true);
  if (!found || !place) return undefined;
  const { cut } = place;
  const { xml, units, markup } = found;
  const path = pathOf(found, "text" in cut ? cut.text : cut.at.container);
  const simple = path.find((element) => element.tagName === "w:fldSimple");
  if (simple) {
    return splitParagraphSource(
      { ...found.source, sourceXml: writtenOut(found, simple) },
      offset,
      nextRevisionId,
      options
    );
  }
  const content = divide(found, cut, path, 0, nextRevisionId);
  if (!content) return undefined;

  // The paragraph properties: the mark stays at the end of the second half.
  const secondIsOriginal = options.secondIsOriginal ?? place.offset === 0;
  const properties = found.pPr ? treeOf(found.pPr) : undefined;
  const mark = properties && [...properties.byStart.values()].find((element) =>
    element.tagName === "w:rPr" && element.parentStart === 0);
  const markProperties = withProperties(slice(found.pPr, mark), "w:rPr", MARK_REVISIONS);
  const firstProperties = markProperties === undefined ? undefined : withProperties(
    found.pPr,
    "w:pPr",
    new Map([
      ["w:sectPr", undefined],
      ["w:rPr", markProperties || undefined],
      ...(secondIsOriginal ? [["w:pPrChange", undefined] as const] : []),
    ])
  );
  const secondProperties = secondIsOriginal
    ? found.pPr
    : withProperties(found.pPr, "w:pPr", new Map([["w:pPrChange", undefined]]));
  if (firstProperties === undefined || secondProperties === undefined) return undefined;

  const split = "text" in cut ? cut.unit : -1;
  const boundary = split >= 0 ? split : (() => {
    const next = units.findIndex(({ piece }) => piece && piece.element.start >= cut.position);
    return next < 0 ? units.length : next;
  })();
  const children = units.map(({ child }) => child);
  let firstChildren = children.slice(0, boundary);
  let secondChildren = children.slice(boundary);
  if (split >= 0) {
    const child = children[split] as TextRunNode;
    const length = (cut as Extract<Cut, { length: number }>).length;
    firstChildren = [...firstChildren, { ...child, text: child.text.slice(0, length) }];
    secondChildren = [{ ...child, text: child.text.slice(length) }, ...secondChildren.slice(1)];
  }
  firstChildren = filled(firstChildren);
  secondChildren = filled(secondChildren);

  let [before, after] = content;
  // An empty half keeps a run for the formatting of what is typed there.
  const emptyRun = (like: Unit | undefined): [string, TextRunNode] => {
    const { look, style } = formattingFor(found, like);
    return [`<w:r>${look}<w:t/></w:r>`, { type: "text", text: "", style }];
  };
  const texts = textUnits(units);
  if (firstChildren.length === 0) {
    const [run, child] = emptyRun(texts[0]);
    before += run;
    firstChildren = [child];
  }
  if (secondChildren.length === 0) {
    const [run, child] = emptyRun(texts[texts.length - 1]);
    after = run + after;
    secondChildren = [child];
  }

  let from = 0;
  const firstReview: NonNullable<ParagraphNode["reviewContent"]> = [];
  const secondReview: NonNullable<ParagraphNode["reviewContent"]> = [];
  for (const fragment of source.reviewContent ?? []) {
    const at = xml.indexOf(fragment.sourceXml, from);
    if (at < 0) return undefined;
    from = at + 1;
    (at < cut.position ? firstReview : secondReview).push(fragment);
  }

  const open = openTagOf(found.root);
  const first = rewritten(
    {
      ...found.source,
      reviewContent: firstReview.length ? firstReview : undefined,
      sourceParagraphMarkPropertiesXml: undefined,
      paragraphMarkDeleted: undefined,
    },
    paragraphXml(open, firstProperties + before),
    firstChildren
  );
  const second = rewritten(
    { ...found.source, reviewContent: secondReview.length ? secondReview : undefined },
    paragraphXml(
      open.replace(/\s+w14:(?:paraId|textId)\s*=\s*(?:"[^"]*"|'[^']*')/g, ""),
      secondProperties + after
    ),
    secondChildren
  );
  if (!first || !second ||
      first.children.map(shownText).join("") !== found.text.slice(0, place.offset) ||
      second.children.map(shownText).join("") !== found.text.slice(place.offset)) {
    return undefined;
  }
  return [first, second];
}

/** What of some removed markup is still needed by what stays. */
function remainsOf(dropped: readonly DroppedSource[]): { xml: string; anchors: ParagraphChildNode[] } | undefined {
  const trees: Tree[] = [];
  for (const { xml } of dropped) {
    const tree = treeOf(xml);
    if (!tree) return undefined;
    trees.push(tree);
  }
  const elements = trees.flatMap((tree) => [...tree.byStart.values()]);
  const rangeKey = (element: XmlElementRange): string =>
    `${element.tagName.replace(/(?:Start|End)$/, "")} ${xmlAttribute(element.openTag, "w:id")}`;
  const starts = new Set(elements.filter((element) => START_MARKS.test(element.tagName)).map(rangeKey));
  const ends = new Set(elements.filter((element) => END_MARKS.test(element.tagName)).map(rangeKey));
  // Both ends of these are removed: nothing is left of them.
  const gone = new Set([...starts].filter((key) => ends.has(key)));
  const goneFields = new Set<XmlElementRange>();
  const open: XmlElementRange[][] = [];
  for (const element of elements) {
    if (element.tagName === "w:fldChar") {
      const type = xmlAttribute(element.openTag, "w:fldCharType");
      if (type === "begin") open.push([element]);
      else open[open.length - 1]?.push(element);
      if (type === "end") for (const member of open.pop() ?? []) goneFields.add(member);
    } else if (element.tagName === "w:instrText") {
      open[open.length - 1]?.push(element);
    }
  }

  const anchors: ParagraphChildNode[] = [];
  let xml = "";
  trees.forEach((tree, index) => {
    const removed = dropped[index]!;
    const controls: Array<[number, number]> = [];
    let from = 0;
    for (const anchor of removed.anchors ?? []) {
      if (anchor.type === "text") continue;
      anchors.push(anchor);
      if (anchor.type !== "form-field" || !anchor.sourceXml) continue;
      const at = removed.xml.indexOf(anchor.sourceXml, from);
      if (at >= 0) controls.push([at, (from = at + anchor.sourceXml.length)]);
    }
    const prune = (element: XmlElementRange): string => {
      const name = element.tagName;
      if (controls.some(([start, end]) => start <= element.start && element.end <= end) ||
          (removed.anchors && OBJECTS.has(name))) {
        return slice(removed.xml, element);
      }
      if (START_MARKS.test(name) || END_MARKS.test(name)) {
        return gone.has(rangeKey(element)) ? "" : slice(removed.xml, element);
      }
      if (name === "w:fldChar" || name === "w:instrText") {
        return goneFields.has(element) ? "" : slice(removed.xml, element);
      }
      if (name === "w:commentReference") {
        return gone.has(`w:commentRange ${xmlAttribute(element.openTag, "w:id")}`) ? "" : slice(removed.xml, element);
      }
      if (PROPERTIES.has(name) || OBJECTS.has(name)) return "";
      const children = tree.children(element);
      const inner = children.map(prune).join("");
      if (!inner) return "";
      // A run, and what a run must stay in, is kept around what is left.
      const wraps = name === "w:r" || ((WRAPPERS.has(name) || REVISIONS.has(name)) && /<w:r[\s>]/.test(inner));
      if (!wraps) return inner;
      const properties = children.filter((child) => PROPERTIES.has(child.tagName))
        .map((child) => slice(removed.xml, child)).join("");
      return `${element.openTag}${properties}${inner}</${name}>`;
    };
    const root = tree.byStart.get(0);
    if (root) xml += prune(root);
  });
  return { xml, anchors };
}

/** The content of a paragraph without the runs that only mark the caret. */
function contentWithoutEmptyRuns(found: Read): string {
  const { xml, tree, root } = found;
  return tree.children(root)
    .filter((element) => element.tagName !== "w:pPr")
    .filter((element) => !(element.tagName === "w:r" &&
      tree.children(element).every((child) => child.tagName === "w:rPr" ||
        (child.tagName === "w:t" && (child.selfClosing || child.openEnd === child.closeStart)))))
    .map((element) => slice(xml, element))
    .join("");
}

/** A named child of the paragraph properties, as written. */
function propertyOf(pPr: string, name: string): string | undefined {
  const tree = pPr ? treeOf(pPr) : undefined;
  const found = tree && [...tree.byStart.values()].find((element) =>
    element.tagName === name && element.parentStart === 0);
  return found ? slice(pPr, found) : undefined;
}

/**
 * Two paragraphs as one, in their markup: the content of the first, what has to
 * stay of the removed content between them, and the content of the second. The
 * paragraph mark, with its section break, is that of the second; the other
 * properties are the first's, or the second's with `keepSecondProperties`.
 */
export function joinParagraphSources(
  first: ParagraphNode,
  second: ParagraphNode | undefined,
  dropped: readonly DroppedSource[] = [],
  keepSecondProperties = false
): ParagraphNode | undefined {
  const remains = remainsOf(dropped);
  if (!remains) return undefined;
  const kept = remains.xml || remains.anchors.length;
  // An empty paragraph without markup adds nothing to the other.
  if (second && !first.sourceXml && isBlank(first) && !kept) {
    return second.sourceXml ? second : undefined;
  }
  const a = read(first);
  const b = second?.sourceXml ? read(second) : undefined;
  if (!a || (second && !b && !(isBlank(second) && !second.sourceXml))) return undefined;

  let properties: string | undefined;
  if (keepSecondProperties && b) {
    properties = b.pPr;
  } else if (second) {
    const mark = b
      ? propertyOf(b.pPr, "w:rPr")
      : withProperties(propertyOf(a.pPr, "w:rPr") ?? "", "w:rPr", MARK_REVISIONS) || undefined;
    properties = withProperties(a.pPr, "w:pPr", new Map([
      ["w:sectPr", b && propertyOf(b.pPr, "w:sectPr")],
      ["w:rPr", mark],
    ]));
  } else {
    properties = a.pPr;
  }
  if (properties === undefined) return undefined;

  const firstChildren = a.units.map(({ child }) => child);
  const secondChildren = b ? b.units.map(({ child }) => child) : [];
  let children = [...filled(firstChildren), ...remains.anchors, ...filled(secondChildren)];
  const written = children.length > 0;
  if (!written) children = [firstChildren[0] ?? secondChildren[0] ?? { type: "text", text: "" }];
  const whole = (found: Read): string => found.xml.slice(found.content, found.root.closeStart);
  const content = written
    ? contentWithoutEmptyRuns(a) + remains.xml + (b ? contentWithoutEmptyRuns(b) : "")
    : whole(a) + remains.xml + (b ? contentWithoutEmptyRuns(b) : "");

  const mark = second ?? first;
  const reviewContent = [...(first.reviewContent ?? []), ...(second?.reviewContent ?? [])];
  const joined = rewritten(
    {
      ...a.source,
      style: keepSecondProperties && second ? second.style : first.style,
      paragraphMarkStyle: mark.paragraphMarkStyle,
      sourceParagraphMarkStyle: mark.sourceParagraphMarkStyle,
      sourceParagraphMarkFormatting: mark.sourceParagraphMarkFormatting,
      sourceParagraphMarkPropertiesXml: mark.sourceParagraphMarkPropertiesXml,
      paragraphMarkDeleted: mark.paragraphMarkDeleted,
      reviewContent: reviewContent.length ? reviewContent : undefined,
      bookmarks: first.bookmarks || second?.bookmarks ? [] : undefined,
    },
    paragraphXml(openTagOf(a.root), properties + content),
    children
  );
  const expected = a.text + remains.anchors.map(shownText).join("") + (b?.text ?? "");
  return joined && joined.children.map(shownText).join("") === expected ? joined : undefined;
}

/**
 * The paragraph with pending text written into its markup, and simple fields
 * written the long way, so that text can be typed in it.
 */
export function settledParagraphSource(paragraph: ParagraphNode): ParagraphNode | undefined {
  const found = read(paragraph);
  if (!found) return undefined;
  const simple = [...found.tree.byStart.values()].find((element) => element.tagName === "w:fldSimple");
  if (simple) {
    return settledParagraphSource({ ...found.source, sourceXml: writtenOut(found, simple) });
  }
  return rewritten(found.source, found.xml, found.source.children);
}

/**
 * A paragraph without text that looks like another one: its properties, without
 * the record of a change to them, and a run formatted like its last text.
 */
export function emptyParagraphLike(paragraph: ParagraphNode): ParagraphNode | undefined {
  const found = read(paragraph);
  const properties = found && withProperties(found.pPr, "w:pPr", new Map([["w:pPrChange", undefined]]));
  if (!found || properties === undefined) return undefined;
  const texts = textUnits(found.units);
  const { look, style } = formattingFor(found, texts[texts.length - 1]);
  return rewritten(
    { ...found.source, bookmarks: undefined, reviewContent: undefined },
    `<w:p>${properties}<w:r>${look}<w:t/></w:r></w:p>`,
    [{ type: "text", text: "", style }]
  );
}

/**
 * Gives an empty paragraph cut off another one a style of its own, keeping only
 * the section break and the revisions of the paragraph mark. The look that
 * comes with the style is written into its run. Returns nothing when that
 * cannot be done.
 */
export function withStyleOfItsOwn(
  paragraph: ParagraphNode,
  nextRevisionId: () => string
): ParagraphNode | undefined {
  const xml = paragraph.sourceXml;
  const tree = xml ? treeOf(xml) : undefined;
  const root = tree?.byStart.get(0);
  if (!xml || !tree || !root) return paragraph;
  const pPr = slice(xml, tree.children(root).find((child) => child.tagName === "w:pPr"));
  const section = propertyOf(pPr, "w:sectPr");
  const mark = propertyOf(pPr, "w:rPr") ?? "";
  const marks = mark ? treeOf(mark) : undefined;
  const revisions = marks?.children(marks.byStart.get(0)!)
    .filter((child) => MARK_REVISIONS.has(child.tagName))
    .map((child) => slice(mark, child)).join("");
  const { styleId, rightToLeft } = paragraph.style ?? {};
  const properties = withProperties("", "w:pPr", new Map([
    ["w:pStyle", styleId ? setXmlAttribute("<w:pStyle/>", "w:val", styleId) : undefined],
    ["w:bidi", rightToLeft ? "<w:bidi/>" : undefined],
    ["w:rPr", revisions ? `<w:rPr>${revisions}</w:rPr>` : undefined],
    ["w:sectPr", section],
  ]));
  if (properties === undefined) return undefined;
  const plain = rewritten(
    paragraph,
    `${openTagOf(root)}${properties}<w:r><w:t/></w:r></w:p>`,
    paragraph.children.map((child) => ({ ...child, style: undefined }) as ParagraphChildNode)
  );
  return plain && formatParagraphSource(plain, { ...plain, children: paragraph.children }, nextRevisionId);
}
