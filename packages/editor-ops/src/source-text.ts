import type {
  ParagraphChildNode,
  ParagraphNode,
  TextRunNode,
  TextStyle,
} from "@extend-ai/react-docx-doc-model";
import {
  decodeXmlText,
  escapeXmlText,
  formFieldDisplayValue,
  scanBalancedXml,
  setXmlAttribute,
  xmlAttribute,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";

/**
 * Markup whose text is not changed by rewriting a `w:t` where it stands:
 * compound revisions, simple fields, and embedded documents. A paragraph that
 * holds any of these is edited the way it was before.
 */
const NOT_EDITED_IN_PLACE = new Set([
  "w:ins",
  "w:del",
  "w:delText",
  "w:delInstrText",
  "w:moveFrom",
  "w:moveTo",
  "w:moveFromRangeStart",
  "w:moveFromRangeEnd",
  "w:moveToRangeStart",
  "w:moveToRangeEnd",
  "w:conflictIns",
  "w:conflictDel",
  "w:customXmlInsRangeStart",
  "w:customXmlInsRangeEnd",
  "w:customXmlDelRangeStart",
  "w:customXmlDelRangeEnd",
  "w:customXmlMoveFromRangeStart",
  "w:customXmlMoveFromRangeEnd",
  "w:customXmlMoveToRangeStart",
  "w:customXmlMoveToRangeEnd",
  "w:rPrChange",
  "w:pPrChange",
  "w:sectPrChange",
  "w:numberingChange",
  "w:fldSimple",
  "w:ruby",
  "w:subDoc",
  "w:altChunk",
]);

/** Content kept whole, whatever is in it, while the text around it changes. */
export const OBJECTS = new Set([
  "w:drawing",
  "w:pict",
  "w:object",
  "m:oMath",
  "m:oMathPara",
  "mc:AlternateContent",
]);

const NOTE_REFERENCES = new Map([
  ["w:footnoteReference", "footnote"],
  ["w:endnoteReference", "endnote"],
]);

/**
 * Properties of a content control that is only a wrapper: text typed in it
 * stays there. With any other, the text is a placeholder, comes from data
 * elsewhere in the file or may not be changed, and is kept as it is.
 */
const PLAIN_CONTROL_PROPERTIES = new Set([
  "w:rPr",
  "w:alias",
  "w:tag",
  "w:id",
  "w:placeholder",
  "w:richText",
  "w15:appearance",
  "w15:color",
]);

/** Whether text typed in a content control with this property stays there. */
export function isPlainControlProperty(element: XmlElementRange): boolean {
  const lock = element.tagName === "w:lock" && xmlAttribute(element.openTag, "w:val");
  return PLAIN_CONTROL_PROPERTIES.has(element.tagName) || lock === "sdtLocked" || lock === "unlocked";
}

/** Elements that may stand between a paragraph and its runs. */
const RUN_WRAPPERS = new Set([
  "w:hyperlink",
  "w:smartTag",
  "w:customXml",
  "w:dir",
  "w:bdo",
  "w:sdt",
  "w:sdtContent",
]);

/** Run content that the document model holds as one character of its own. */
const CHARACTER_ELEMENTS = new Map([
  ["w:tab", "\t"],
  ["w:br", "\n"],
  ["w:cr", "\n"],
  ["w:noBreakHyphen", "\u2011"],
  ["w:softHyphen", "\u00ad"],
]);

/**
 * Characters XML 1.0 cannot carry, and the carriage return it would rewrite.
 * A tab and a line feed are not among them: each is written as an element.
 */
const NOT_WRITTEN_AS_TEXT = /[\u0000-\u0008\u000b-\u001f\ufffe\uffff]/;

/** A stretch of markup new runs can stand beside, but not inside. */
interface Kept {
  start: number;
  end: number;
  /** Where a run put before or after it goes, if one can be put there. */
  before?: number;
  after?: number;
  /** Without these elements its text is ordinary text of the paragraph. */
  release?: XmlElementRange[];
}

/**
 * One stretch of the paragraph's content and the element that holds it. The
 * document model has one child for each, in the same order.
 */
interface Piece {
  /**
   * A `w:t`, an element that stands for a single character, or content that
   * is not text: a note reference, an object, a form control.
   */
  kind: "text" | "character" | "note" | "object" | "control";
  text: string;
  /** A character named by its place in a font. The run says which it is. */
  symbol?: boolean;
  element: XmlElementRange;
  /** Set when the piece is not changed, only what stands around it. */
  kept?: Kept;
}

/** A child of the paragraph, with the markup it was read from if known. */
export interface Unit {
  child: ParagraphChildNode;
  piece?: Piece;
}

export interface Markup {
  root: XmlElementRange;
  /** Text and the elements that stand for a character, and nothing else. */
  pieces: Piece[];
  /** All content in order, empty text elements among it. */
  content: Piece[];
  /** True when there is content besides text, or text that is not changed. */
  mixed: boolean;
  /** Every `w:t` in a run, with or without text. */
  textElements: Array<{ element: XmlElementRange; run: XmlElementRange }>;
  insertions: Map<number, XmlElementRange>;
  /** The run properties of the paragraph mark, as written. */
  markProperties: string;
  /** The run properties of a run, as written. */
  runProperties: Map<number, string>;
  /** Where each named bookmark starts. */
  bookmarks: number[];
  /** Read with its simple fields, which only formatting may reach into. */
  simpleFields: boolean;
}

/** What a piece becomes: text, a character element, or markup kept as it is. */
interface Token {
  kind: "text" | "character";
  text: string;
  keep?: string;
}

type Where = "in" | "after" | "before" | "instead";

/** A run of its own for the typed text, before the child at an index. */
interface AddedRun {
  index: number;
  runs: TextRunNode[];
  /** Where it goes in the markup, and the run properties it is written with. */
  at: number;
  properties: string;
}

/** What each child becomes; one without tokens is kept as it is. */
interface Plan {
  tokens: Array<Token[] | undefined>;
  added?: AddedRun;
}

/**
 * The same change, described where it stays clear of what may not be changed.
 * A "1" typed in front of "1/2/2026" reads as well as one typed after its
 * first character, and only the first of the two leaves the date alone.
 */
export function clearOf(
  touches: (start: number, end: number) => boolean,
  original: string,
  text: string,
  change: { start: number; end: number }
): { start: number; end: number } {
  const growth = text.length - original.length;
  let { start, end } = change;
  // Never between the two halves of one character.
  while (touches(start, end) || /^[\udc00-\udfff]/.test(original.slice(start, start + 1))) {
    if (start === 0 || original[end - 1] !== text[end - 1 + growth]) {
      return change;
    }
    start -= 1;
    end -= 1;
  }
  return { start, end };
}

export function shownText(child: ParagraphChildNode): string {
  return child.type === "text"
    ? child.text
    : child.type === "form-field"
      ? formFieldDisplayValue(child)
      : "";
}

/** Where the paragraph's form controls stand in its markup, by their start. */
function controlRanges(
  xml: string,
  children: ParagraphChildNode[]
): Map<number, number> | undefined {
  const ranges = new Map<number, number>();
  let from = 0;
  for (const child of children) {
    if (child.type !== "form-field") continue;
    const start = child.sourceXml ? xml.indexOf(child.sourceXml, from) : -1;
    if (start < 0) return undefined;
    from = start + child.sourceXml!.length;
    ranges.set(start, from);
  }
  return ranges;
}

/** A complex field the reader is inside of. */
interface OpenField {
  begin: XmlElementRange;
  run: XmlElementRange;
  instruction: string;
  /** Where the result starts; there is none until then. */
  separate?: number;
  /** What makes it a field, for one whose instruction is plain text. */
  marks?: XmlElementRange[];
}

export function readMarkup(
  xml: string,
  children: ParagraphChildNode[] = [],
  simpleFields = false
): Markup | undefined {
  const controls = controlRanges(xml, children);
  if (!controls) {
    return undefined;
  }
  const scan = scanBalancedXml(xml);
  if (scan.malformed) {
    return undefined;
  }
  const byStart = new Map<number, XmlElementRange>();
  let root: XmlElementRange | undefined;
  const visible: XmlElementRange[] = [];
  const insertions = new Map<number, XmlElementRange>();
  const propertyRevisions = new Map<number, XmlElementRange[]>();
  const inheritedProperties = (element: XmlElementRange): string => {
    let value = xml.slice(element.start, element.end);
    for (const revision of propertyRevisions.get(element.start) ?? []) {
      value = value.slice(0, revision.start - element.start) + value.slice(revision.end - element.start);
    }
    return value;
  };
  const bookmarks: number[] = [];
  let skippedEnd = -1;
  let inControl = false;
  for (const element of scan.elements) {
    const names = element.tagName === "w:bookmarkStart" &&
      xmlAttribute(element.openTag, "w:name") !== undefined;
    if (element.start < skippedEnd) {
      if (names && inControl) bookmarks.push(element.start);
      continue;
    }
    inControl = false;
    if (names) bookmarks.push(element.start);
    const parent = element.parentStart === undefined ? undefined : byStart.get(element.parentStart);
    // A revision may also lie inside another's insertion or move.
    const textRevision = parent !== undefined && (parent.tagName === "w:p" ||
      parent.tagName === "w:hyperlink" || insertions.has(parent.start));
    // Preserve revisions in the source without copying them into newly typed runs.
    if (parent?.tagName === "w:rPr" && (element.tagName === "w:rPrChange" ||
        (parent.parentStart !== undefined && byStart.get(parent.parentStart)?.tagName === "w:pPr" &&
          (element.tagName === "w:del" || element.tagName === "w:ins")))) {
      const changes = propertyRevisions.get(parent.start) ?? [];
      changes.unshift(element);
      propertyRevisions.set(parent.start, changes);
      skippedEnd = element.end;
      continue;
    }
    if ((textRevision && (element.tagName === "w:del" || element.tagName === "w:moveFrom")) ||
        (parent?.tagName === "w:pPr" && element.tagName === "w:pPrChange") ||
        (textRevision && /^w:move(?:From|To)Range(?:Start|End)$/.test(element.tagName))) {
      skippedEnd = element.end;
      continue;
    }
    const insertion = textRevision && (element.tagName === "w:ins" || element.tagName === "w:moveTo")
      ? element : parent && insertions.get(parent.start);
    if (insertion) insertions.set(element.start, insertion);
    visible.push(element);
    const controlEnd = controls.get(element.start);
    if (controlEnd !== undefined || OBJECTS.has(element.tagName)) {
      byStart.set(element.start, element);
      skippedEnd = controlEnd ?? element.end;
      inControl = controlEnd !== undefined;
      continue;
    }
    if (NOT_EDITED_IN_PLACE.has(element.tagName) && insertion !== element &&
        !(simpleFields && element.tagName === "w:fldSimple")) {
      return undefined;
    }
    byStart.set(element.start, element);
    if (element.parentStart === undefined) {
      if (root) {
        return undefined;
      }
      root = element;
    }
  }
  if (
    !root ||
    root.tagName !== "w:p" ||
    xml.slice(0, root.start).trim() ||
    xml.slice(root.end).trim()
  ) {
    return undefined;
  }

  const pieces: Piece[] = [];
  const content: Piece[] = [];
  const keptRanges: Kept[] = [];
  const openFields: OpenField[] = [];
  // A run beside something in a link or a revision would be part of that too,
  // so only what stands directly in the paragraph has a place beside it.
  const beside = (first: XmlElementRange, last = first): Partial<Kept> =>
    first.parentStart === root.start && last.parentStart === root.start
      ? { before: first.start, after: last.end }
      : {};
  const textElements: Markup["textElements"] = [];
  const runProperties = new Map<number, string>();
  let paragraphProperties: XmlElementRange | undefined;
  let markProperties = "";
  // The scan lists elements in document order, a parent before its children.
  for (const element of visible) {
    const parent =
      element.parentStart === undefined
        ? undefined
        : byStart.get(element.parentStart);
    if (!parent) {
      continue;
    }
    const controlEnd = controls.get(element.start);
    if (controlEnd !== undefined || OBJECTS.has(element.tagName)) {
      const end = controlEnd ?? element.end;
      const holder = parent.tagName === "w:r" ? parent : { ...element, end };
      content.push({
        kind: controlEnd === undefined ? "object" : "control",
        text: "",
        element,
        kept: { start: element.start, end, ...beside(holder) },
      });
      continue;
    }
    if (element.tagName === "w:fldSimple") {
      keptRanges.push({ start: element.start, end: element.end, ...beside(element) });
      continue;
    }
    if (parent.tagName === "w:sdtPr") {
      const control = byStart.get(parent.parentStart!);
      if (control && !isPlainControlProperty(element)) {
        keptRanges.push({
          start: control.start,
          end: control.end,
          ...beside(control),
          release: [element],
        });
      }
      continue;
    }
    if (element.tagName === "w:r") {
      for (
        let above: XmlElementRange | undefined = parent;
        above && above !== root;
        above =
          above.parentStart === undefined
            ? undefined
            : byStart.get(above.parentStart)
      ) {
        if (!RUN_WRAPPERS.has(above.tagName) && above.tagName !== "w:fldSimple" &&
            insertions.get(above.start) !== above) {
          return undefined;
        }
      }
      continue;
    }
    if (parent.tagName !== "w:r") {
      if (element.tagName === "w:t") {
        // Text outside a run is not something this reader follows.
        return undefined;
      }
      if (parent === root) {
        if (element.tagName === "w:pPr" && !paragraphProperties) {
          paragraphProperties = element;
        }
      } else if (parent === paragraphProperties && element.tagName === "w:rPr") {
        markProperties = inheritedProperties(element);
      }
      continue;
    }
    if (element.tagName === "w:rPr") {
      runProperties.set(parent.start, inheritedProperties(element));
      continue;
    }
    if (element.tagName === "w:instrText") {
      const field = openFields[openFields.length - 1];
      field?.marks?.push(element);
      if (field && !element.selfClosing) {
        field.instruction += xml.slice(element.openEnd, element.closeStart);
      }
      continue;
    }
    if (element.tagName === "w:fldChar") {
      const type = xmlAttribute(element.openTag, "w:fldCharType");
      const field = openFields[openFields.length - 1];
      if (type === "begin") {
        // An instruction with a field in it shows no text of its own.
        if (field && field.separate === undefined) field.marks = undefined;
        openFields.push({ begin: element, run: parent, instruction: "", marks: [element] });
      } else if (type === "separate") {
        if (field) field.separate ??= element.start;
        field?.marks?.push(element);
      } else if (type === "end" && field) {
        openFields.pop();
        // What a link shows is ordinary text. What any other field shows is
        // worked out by Word, and is not changed here.
        const link = /^\s*HYPERLINK\b/i.test(field.instruction);
        keptRanges.push({
          start: field.begin.start,
          end: link ? field.separate ?? element.end : element.end,
          ...(link ? {} : beside(field.run, parent)),
          release: field.separate !== undefined && field.marks ? [...field.marks, element] : undefined,
        });
      }
      continue;
    }
    if (NOTE_REFERENCES.has(element.tagName)) {
      content.push({
        kind: "note",
        text: "",
        element,
        kept: { start: element.start, end: element.end, ...beside(parent) },
      });
      continue;
    }
    if (element.tagName === "w:t") {
      const written = element.selfClosing
        ? ""
        : xml.slice(element.openEnd, element.closeStart);
      if (written.includes("<")) {
        return undefined;
      }
      // A line break in the file itself is a space in the text.
      const text = decodeXmlText(written.replace(/\r\n?|\n/g, " "));
      textElements.push({ element, run: parent });
      const piece: Piece = { kind: "text", text, element };
      content.push(piece);
      if (text.length > 0) {
        pieces.push(piece);
      }
      continue;
    }
    if (element.tagName === "w:sym") {
      const piece: Piece = { kind: "character", text: "", symbol: true, element };
      content.push(piece);
      pieces.push(piece);
      continue;
    }
    const character = CHARACTER_ELEMENTS.get(element.tagName);
    if (character !== undefined) {
      const piece: Piece = { kind: "character", text: character, element };
      content.push(piece);
      pieces.push(piece);
    }
  }
  // A field that ends in a later paragraph, as a table of contents does, has
  // its result edited like any text. Only its instruction is kept.
  for (const field of openFields) {
    keptRanges.push({
      start: field.begin.start,
      end: field.separate ?? root.end,
    });
  }
  // The widest range comes first, so that a new run is put outside a field
  // and not between the two that make up a nested one.
  keptRanges.sort((a, b) => b.end - b.start - (a.end - a.start));
  for (const piece of content) {
    piece.kept =
      keptRanges.find(
        (range) =>
          range.start <= piece.element.start && piece.element.start < range.end
      ) ?? piece.kept;
  }
  return {
    root,
    pieces,
    content,
    mixed: content.some((piece) => piece.kept !== undefined),
    textElements,
    insertions,
    markProperties,
    runProperties,
    bookmarks,
    simpleFields,
  };
}

/** Only expose text insertions whose visible runs still match the source. */
export function pendingTextInsertions(paragraph: ParagraphNode) {
  const xml = paragraph.sourceXml;
  if (!xml?.includes("<w:ins") || paragraph.sourceTextPatch || !isPlainText(paragraph.children)) return [];
  const markup = readMarkup(xml);
  if (!markup || markup.mixed || !spells(markup.pieces, paragraph.children)) return [];
  const text = new Map<XmlElementRange, string>();
  for (const piece of markup.pieces) {
    const parent = markup.insertions.get(piece.element.start);
    if (parent?.tagName === "w:ins") text.set(parent, (text.get(parent) ?? "") + piece.text);
  }
  return Array.from(text, ([element, value]) => ({
    element,
    id: xmlAttribute(element.openTag, "w:id"),
    author: xmlAttribute(element.openTag, "w:author"),
    text: value,
    xml: xml.slice(element.start, element.end),
  }));
}

function isPlainText(
  children: ParagraphNode["children"]
): children is TextRunNode[] {
  return children.every(
    (child) =>
      child.type === "text" &&
      child.fieldInstruction === undefined &&
      child.noteReference === undefined
  );
}

/**
 * Formatting is compared the way the editor compares it, by what it is
 * written as. Kept for one edit only: a style changed afterwards must not be
 * remembered as it was.
 */
let styleKeys = new WeakMap<TextStyle, string>();

export function startStyleComparison(): void {
  styleKeys = new WeakMap();
}

export function styleKey(style: TextStyle | undefined): string {
  if (!style) {
    return "{}";
  }
  let key = styleKeys.get(style);
  if (key === undefined) {
    key = JSON.stringify(style);
    styleKeys.set(style, key);
  }
  return key;
}

function cloneStyle(style: TextStyle | undefined): TextStyle | undefined {
  return style
    ? {
        ...style,
        runBorder: style.runBorder ? { ...style.runBorder } : undefined,
        textShadow: style.textShadow ? { ...style.textShadow } : undefined,
        textOutline: style.textOutline ? { ...style.textOutline } : undefined,
      }
    : undefined;
}

/**
 * True when the runs still carry the formatting the markup was read with, so
 * that a run and the element it came from are known to look the same.
 */
export function matchesProvenance(source: ParagraphNode): boolean {
  const runs = source.children.filter((child) => child.type === "text");
  const provenance = source.sourceRunProvenance?.runs;
  if (provenance === undefined) {
    // A paragraph that holds more than text is read without it. Whatever
    // changes the formatting of such a paragraph changes its markup along
    // with it, or takes the markup away.
    return runs.length < source.children.length;
  }
  return (
    provenance.length === runs.length &&
    runs.every((run, index) => {
      const from = provenance[index]!;
      return (
        noteKey(from.noteReference) === noteKey(run.noteReference) &&
        from.link === run.link &&
        styleKey(from.style) === styleKey(run.style)
      );
    })
  );
}

function noteKey(note: TextRunNode["noteReference"]): string | undefined {
  return note && `${note.kind} ${note.id}`;
}

/**
 * The paragraph's children, each with the markup it was read from, or nothing
 * when the markup does not say what the children do.
 *
 * Some objects are not shown and have no child. When there are not as many
 * objects as pictures it is not known which is which, and the pictures are
 * left without their markup. Nothing is lost by that: they stay where they
 * are, but no run can be put beside them.
 */
function paired(
  markup: Markup,
  children: ParagraphChildNode[]
): Unit[] | undefined {
  const pair = (content: Piece[], pictures: boolean): Unit[] | undefined => {
    let next = 0;
    const units: Unit[] = [];
    for (const child of children) {
      if (child.type === "image" && !pictures) {
        units.push({ child });
        continue;
      }
      const note = child.type === "text" ? child.noteReference : undefined;
      const text = child.type === "text" && !note ? child.text : undefined;
      // An empty text element has a child only while the caret is in it.
      while (text !== "" && isEmptyText(content[next])) next += 1;
      const piece = content[next];
      if (text === "" && !isEmptyText(piece)) {
        units.push({ child });
        continue;
      }
      const same =
        piece !== undefined &&
        (child.type === "image"
          ? piece.kind === "object"
          : child.type === "form-field"
            ? piece.kind === "control"
            : note
              ? piece.kind === "note" &&
                note.kind === NOTE_REFERENCES.get(piece.element.tagName) &&
                String(note.id) === xmlAttribute(piece.element.openTag, "w:id")
              : says(piece, text!));
      if (!same) {
        return undefined;
      }
      units.push({ child, piece });
      next += 1;
    }
    return content.slice(next).every(isEmptyText) ? units : undefined;
  };
  return (
    pair(markup.content, true) ??
    pair(
      markup.content.filter((piece) => piece.kind !== "object"),
      false
    )
  );
}

/** True when the piece is this text; a symbol is whatever its run shows. */
function says(piece: Piece, text: string): boolean {
  if (piece.symbol && Array.from(text).length === 1) piece.text = text;
  return (piece.kind === "text" || piece.kind === "character") && piece.text === text;
}

function isEmptyText(piece: Piece | undefined): boolean {
  return piece?.kind === "text" && piece.text === "";
}

/** True when the markup spells the runs: one piece a run, in order. */
function spells(pieces: Piece[], runs: TextRunNode[]): boolean {
  if (pieces.length === 0) {
    return runs.length === 1 && runs[0]!.text === "";
  }
  return (
    pieces.length === runs.length &&
    pieces.every((piece, index) => says(piece, runs[index]!.text))
  );
}

/** What is compared of a paragraph's content besides its text and order. */
interface Compared {
  style: boolean;
  link: boolean;
}

/**
 * The formatting of each stretch of text, however it is cut into runs, and
 * what stands between the stretches.
 */
function formatting(
  children: ParagraphChildNode[],
  compared: Compared = { style: true, link: true }
): Array<{ text: string; style?: string; link?: string; other?: unknown }> {
  const stretches: ReturnType<typeof formatting> = [];
  for (const child of children) {
    if (child.type !== "text" || child.noteReference) {
      stretches.push({
        text: "",
        other: child.type === "text" ? noteKey(child.noteReference) : child,
      });
      continue;
    }
    if (child.text.length === 0) {
      continue;
    }
    const style = compared.style ? styleKey(child.style) : undefined;
    const link = compared.link ? child.link : undefined;
    const last = stretches[stretches.length - 1];
    if (last && !last.other && last.style === style && last.link === link) {
      last.text += child.text;
    } else {
      stretches.push({ text: child.text, style, link });
    }
  }
  return stretches;
}

function sameFormatting(
  left: ParagraphChildNode[],
  right: ParagraphChildNode[],
  compared?: Compared
): boolean {
  const a = formatting(left, compared);
  const b = formatting(right, compared);
  return (
    a.length === b.length &&
    a.every(
      (stretch, index) =>
        stretch.text === b[index]!.text &&
        stretch.style === b[index]!.style &&
        stretch.link === b[index]!.link &&
        stretch.other === b[index]!.other
    )
  );
}

function typedTokens(typed: string): Token[] {
  const tokens: Token[] = [];
  for (const part of typed.split(/(\t|\n)/)) {
    if (part === "\t" || part === "\n") {
      tokens.push({ kind: "character", text: part });
    } else if (part.length > 0) {
      tokens.push({ kind: "text", text: part });
    }
  }
  return tokens;
}

/** Text that ends up side by side goes into one element. */
function joined(tokens: Token[]): Token[] {
  const result: Token[] = [];
  for (const token of tokens) {
    if (token.kind === "text") {
      if (token.text.length === 0) {
        continue;
      }
      const last = result[result.length - 1];
      if (last?.kind === "text") {
        last.text += token.text;
        continue;
      }
    }
    result.push({ ...token });
  }
  return result;
}

export function openTagOf(element: XmlElementRange): string {
  return element.selfClosing
    ? element.openTag.replace(/\s*\/>$/, ">")
    : element.openTag;
}

/**
 * An element with nothing in it, written the short way. The file is saved
 * with it that way in any case, and the markup held here should be what the
 * file says.
 */
export function emptyTag(openTag: string): string {
  return openTag.replace(/\s*\/?>$/, "/>");
}

export function write(tokens: Token[], firstOpenTag: string): string {
  let openTag = firstOpenTag;
  return tokens
    .map((token) => {
      if (token.keep !== undefined) {
        return token.keep;
      }
      if (token.kind === "character") {
        return token.text === "\t" ? "<w:tab/>" : "<w:br/>";
      }
      // Word drops a space at either end of a text element unless told not to.
      const tag = /^\s|\s$/.test(token.text)
        ? setXmlAttribute(openTag, "xml:space", "preserve")
        : openTag;
      openTag = "<w:t>";
      return token.text.length === 0
        ? emptyTag(tag)
        : `${tag}${escapeXmlText(token.text)}</w:t>`;
    })
    .join("");
}

function runsFor(tokens: Token[], from: TextRunNode): TextRunNode[] {
  return tokens.map((token, index) => {
    if (tokens.length === 1 && token.text === from.text) {
      return from;
    }
    return index === 0
      ? { ...from, text: token.text }
      : { ...from, text: token.text, style: cloneStyle(from.style) };
  });
}

export function provenanceOf(
  runs: TextRunNode[]
): NonNullable<ParagraphNode["sourceRunProvenance"]> {
  return {
    runs: runs.map((run) => ({
      style: cloneStyle(run.style),
      link: run.link,
      noteReference: run.noteReference,
    })),
  };
}

/**
 * The paragraph's bookmarks say how many runs stand before each of them. When
 * runs are added or removed, the numbers are counted again from the markup,
 * as a fresh read of it would count them.
 *
 * Returns nothing when the numbers the paragraph came with are not the ones
 * its markup gives, because then it is not known what they count.
 */
function countedBookmarks(
  source: ParagraphNode,
  was: number[],
  now: number[]
): Pick<ParagraphNode, "bookmarks"> | undefined {
  if (now.length !== was.length) {
    return undefined;
  }
  if (now.every((count, index) => count === was[index])) {
    return {};
  }
  const held = source.bookmarks;
  if (held === undefined) {
    return {};
  }
  if (!Array.isArray(held) || held.length !== was.length) {
    return undefined;
  }
  const bookmarks: NonNullable<ParagraphNode["bookmarks"]> = [];
  for (let index = 0; index < held.length; index += 1) {
    const bookmark = held[index];
    if (
      !bookmark ||
      typeof bookmark !== "object" ||
      bookmark.childIndex !== was[index]
    ) {
      return undefined;
    }
    bookmarks.push({ ...bookmark, childIndex: now[index] });
  }
  return { bookmarks };
}

/** For each named bookmark, how many children stand before its start. */
export function bookmarkPlaces(markup: Markup, units: Unit[]): number[] {
  return markup.bookmarks.map((start) => {
    let count = 0;
    units.forEach((unit, index) => {
      if (unit.piece && unit.piece.element.start < start) count = index + 1;
    });
    return count;
  });
}

export function finished(
  source: ParagraphNode,
  from: Markup,
  was: Unit[],
  xml: string,
  children: ParagraphChildNode[],
  text: string
): ParagraphNode | undefined {
  // Read back what was written. The markup has to spell the new runs exactly
  // as it spelled the old ones, or the edit is not made this way.
  const written = readMarkup(xml, children, from.simpleFields);
  const units = written && unitsOf(written, children);
  if (
    !units ||
    written.mixed !== from.mixed ||
    children.map(shownText).join("") !== text
  ) {
    return undefined;
  }
  const bookmarks = countedBookmarks(
    source,
    bookmarkPlaces(from, was),
    bookmarkPlaces(written, units)
  );
  if (!bookmarks) {
    return undefined;
  }
  const old = source.children;
  const sameRuns =
    children.length === old.length &&
    children.every((child, index) => {
      const before = old[index]!;
      return child.type === "text" && before.type === "text"
        ? child.link === before.link &&
            styleKey(child.style) === styleKey(before.style)
        : child === before;
    });
  return {
    ...source,
    ...bookmarks,
    children,
    sourceXml: xml,
    sourceTextPatch: undefined,
    sourceRunProvenance:
      sameRuns || !source.sourceRunProvenance
        ? source.sourceRunProvenance
        : provenanceOf(children.filter((child) => child.type === "text")),
  };
}

/** The children with their markup; text alone has to be spelled run by run. */
export function unitsOf(
  markup: Markup,
  children: ParagraphChildNode[]
): Unit[] | undefined {
  if (markup.mixed) {
    return paired(markup, children);
  }
  if (!isPlainText(children) || !spells(markup.pieces, children)) {
    return undefined;
  }
  return children.map((child, index) => ({
    child,
    piece: markup.pieces[index],
  }));
}

/**
 * The markup without the elements that keep some of its text from being
 * edited, and without the runs that held nothing else.
 */
function released(xml: string, marks: XmlElementRange[]): string {
  const starts = new Set(marks.map((mark) => mark.start));
  const { elements } = scanBalancedXml(xml);
  const removed = marks.map((mark) => {
    const run = elements.find((element) => element.start === mark.parentStart);
    return run?.tagName === "w:r" && elements.every((element) =>
      element.parentStart !== run.start || element.tagName === "w:rPr" || starts.has(element.start))
      ? run
      : mark;
  });
  let next = xml;
  for (const element of [...new Set(removed)].sort((a, b) => b.start - a.start)) {
    next = next.slice(0, element.start) + next.slice(element.end);
  }
  return next;
}

/** Typing into a paragraph that holds no text. */
function fillEmpty(
  source: ParagraphNode,
  empty: TextRunNode,
  target: ParagraphChildNode[],
  markup: Markup,
  xml: string,
  text: string
): ParagraphNode | undefined {
  const tokens = typedTokens(text);
  const runs = runsFor(tokens, empty);
  if (!sameFormatting(runs, target)) {
    return undefined;
  }
  // An empty paragraph's run is formatted like its paragraph mark, which is
  // what Word gives text typed there.
  const likeMark =
    empty.link === undefined &&
    styleKey(empty.style) === styleKey(source.paragraphMarkStyle);
  const only =
    markup.textElements.length === 1 ? markup.textElements[0]! : undefined;
  // One empty text element is where the paragraph's last text was deleted
  // from: the run kept the formatting of that text. In a file that arrives
  // with one, the run is known to match only when it is written exactly like
  // the paragraph mark.
  const reuse =
    only &&
    (!likeMark ||
      (only.run.parentStart === markup.root.start &&
        (markup.runProperties.get(only.run.start) ?? "") ===
          markup.markProperties));
  let next: string;
  if (only && reuse) {
    next =
      xml.slice(0, only.element.start) +
      write(tokens, openTagOf(only.element)) +
      xml.slice(only.element.end);
  } else if (likeMark) {
    const run = `<w:r>${markup.markProperties}${write(tokens, "<w:t>")}</w:r>`;
    next = markup.root.selfClosing
      ? xml.slice(0, markup.root.start) +
        openTagOf(markup.root) +
        run +
        "</w:p>" +
        xml.slice(markup.root.end)
      : xml.slice(0, markup.root.closeStart) +
        run +
        xml.slice(markup.root.closeStart);
  } else {
    return undefined;
  }
  return finished(source, markup, [], next, runs, text);
}

/** Deleting all of a paragraph's text. */
function emptyAll(
  source: ParagraphNode,
  units: Unit[],
  target: ParagraphChildNode[],
  markup: Markup,
  xml: string
): ParagraphNode | undefined {
  const empty = target.length === 1 ? target[0]! : undefined;
  if (empty?.type !== "text" || empty.text !== "") {
    return undefined;
  }
  // The caret keeps the formatting of the text that stood first. An empty
  // text element stays in that run, so that text typed next goes back into
  // the same run.
  const kept = units.find(
    ({ child }) =>
      child.type === "text" &&
      child.link === empty.link &&
      styleKey(child.style) === styleKey(empty.style)
  )?.piece;
  const removed = [
    ...markup.pieces.map((piece) => piece.element),
    ...markup.textElements.map((entry) => entry.element),
  ]
    .filter(
      (element, index, all) =>
        all.findIndex((other) => other.start === element.start) === index
    )
    .sort((left, right) => right.start - left.start);
  let next = xml;
  for (const element of removed) {
    const stays =
      element !== kept?.element
        ? ""
        : emptyTag(kept.kind === "text" ? element.openTag : "<w:t>");
    next = next.slice(0, element.start) + stays + next.slice(element.end);
  }
  return finished(source, markup, units, next, [empty], "");
}

/**
 * A paragraph whose text was changed before by a patch has markup that still
 * holds the text the file came with: the patch is applied when the file is
 * saved, a text element for each run, with a tab or a line break in the text
 * written as an element of its own. This writes the text the runs have now
 * into the markup in the same way, and gives the runs as the new markup
 * spells them, so that the markup can be edited further.
 */
export function withPatchedText(
  xml: string,
  held: TextRunNode[]
): { xml: string; runs: TextRunNode[] } | undefined {
  const markup = readMarkup(xml);
  if (
    !markup ||
    markup.textElements.length !== held.length ||
    new Set(markup.textElements.map((entry) => entry.run.start)).size !==
      held.length ||
    held.some((run) => NOT_WRITTEN_AS_TEXT.test(run.text))
  ) {
    return undefined;
  }
  const parts = held.map((run) => typedTokens(run.text));
  let next = xml;
  for (let index = held.length - 1; index >= 0; index -= 1) {
    const { element } = markup.textElements[index]!;
    const tokens = parts[index]!;
    next =
      next.slice(0, element.start) +
      write(
        tokens.length > 0 ? tokens : [{ kind: "text", text: "" }],
        openTagOf(element)
      ) +
      next.slice(element.end);
  }
  return {
    xml: next,
    runs: held.flatMap((run, index) =>
      parts[index]!.length > 0 ? runsFor(parts[index]!, run) : [run]
    ),
  };
}

/** Materialize any deferred text before changing the properties of its runs. */
export function currentParagraphXml(source: ParagraphNode): string | undefined {
  if (!source.sourceTextPatch || !source.sourceXml) return source.sourceXml;
  if (!isPlainText(source.children)) return;
  return withPatchedText(source.sourceXml, source.children)?.xml;
}

/**
 * Gives each run of a paragraph a text of its own, written where the run's
 * text stands in the paragraph's markup. Returns nothing when a text would
 * reach into something that is kept whole.
 */
export function replaceRunTexts(
  source: ParagraphNode,
  texts: string[]
): ParagraphNode | undefined {
  startStyleComparison();
  if (!source.sourceXml || source.sourceTextPatch || source.commentRanges?.length ||
      !holdsOnlyRemovedRevisions(source) || !matchesProvenance(source)) {
    return undefined;
  }
  const markup = readMarkup(source.sourceXml, source.children);
  const units = markup && unitsOf(markup, source.children);
  if (!units) return undefined;
  let next = source.sourceXml;
  const children: ParagraphChildNode[] = [];
  for (let index = units.length - 1; index >= 0; index -= 1) {
    const { child, piece } = units[index]!;
    const text = texts[index]!;
    if (text === shownText(child)) {
      children.unshift(child);
      continue;
    }
    if (child.type !== "text" || !piece || piece.kept || NOT_WRITTEN_AS_TEXT.test(text)) {
      return undefined;
    }
    const tokens = typedTokens(text);
    const { element } = piece;
    next =
      next.slice(0, element.start) +
      write(tokens, piece.kind === "text" ? openTagOf(element) : "<w:t>") +
      next.slice(element.end);
    children.unshift(...runsFor(tokens, child));
  }
  // A paragraph left without text is written out by the text edit itself.
  return children.length > 0
    ? finished(source, markup, units, next, children, texts.join(""))
    : undefined;
}

/** Only deleted runs may be left out of the visible text. */
export function holdsOnlyRemovedRevisions(source: ParagraphNode): boolean {
  return !source.reviewContent?.some(
    (fragment) => !/^<w:(?:del|moveFrom)\b/.test(fragment.sourceXml)
  );
}

/**
 * The runs that could be written for text typed right beside something that is
 * kept whole. Each is formatted like a run the paragraph has, or like its
 * paragraph mark: one that looks as the text should, or, when nothing says
 * how it should look, the nearest.
 */
function runsBeside(
  units: Unit[],
  markup: Markup,
  source: ParagraphNode,
  style: TextStyle | undefined,
  typed: Token[],
  fits: (index: number) => boolean
): AddedRun[] {
  const added: AddedRun[] = [];
  for (let index = 0; index <= units.length; index += 1) {
    const at =
      units[index - 1]?.piece?.kept?.after ?? units[index]?.piece?.kept?.before;
    if (at === undefined || !fits(index)) {
      continue;
    }
    const like = units
      .flatMap(({ child, piece }, place) =>
        child.type === "text" && piece && (style || !child.noteReference)
          ? [{
              style: child.style,
              properties: markup.runProperties.get(piece.element.parentStart!) ?? "",
              away: place < index ? index - 1 - place : place - index,
            }]
          : []
      )
      .sort((a, b) => a.away - b.away);
    like.push({
      style: source.paragraphMarkStyle,
      properties: markup.markProperties,
      away: Infinity,
    });
    const from = style
      ? like.find((run) => styleKey(run.style) === styleKey(style))
      : like[0];
    if (from) {
      added.push({
        index,
        at,
        properties: from.properties,
        runs: runsFor(typed, { type: "text", text: "", style: cloneStyle(from.style) }),
      });
    }
  }
  return added;
}

/**
 * Changes a paragraph's text by rewriting the text elements of its original
 * markup and nothing else, so that everything around them is saved exactly as
 * the file had it: bookmarks, comment anchors, permission ranges, a page or
 * section break, properties the document model does not hold.
 *
 * Fields, note references, pictures, equations and form controls are kept
 * whole. Text can be typed on either side of them, in a run of its own where
 * there is none to take it. An edit that reaches into the result of a field
 * leaves that as ordinary text; one that reaches into any other of these is
 * not made here.
 *
 * `target` is what the editor's own distribution of the new text gave: the
 * runs it would show. The markup is changed only when it can be made to say
 * the same thing, which means the new text has to take the formatting of a
 * run that is already there. Text in a formatting the paragraph does not have
 * yet is not written here, and this returns nothing.
 *
 * The result is the paragraph a fresh read of the new markup would give: one
 * run for each text element that holds text and for each tab or break, in
 * order. Only when nothing else is left to type in does an empty run stay,
 * beside what is kept, for the formatting of the text that stood there. Comment and bookmark positions are counted in those runs, so runs
 * are not merged or left empty here the way the editor's distribution does.
 *
 * Returns nothing whenever it is not sure, and the caller falls back on
 * writing the paragraph out afresh.
 */
export function editParagraphSourceText(
  source: ParagraphNode,
  target: ParagraphNode["children"],
  text: string,
  insertedStyle: TextStyle | undefined,
  preserveTextRevisions = false,
  inheritReplacedRun = false
): ParagraphNode | undefined {
  startStyleComparison();
  if (
    !source.sourceXml ||
    (!preserveTextRevisions && (source.reviewContent?.length || /<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange)\b/.test(source.sourceXml))) ||
    !holdsOnlyRemovedRevisions(source) ||
    source.commentRanges?.length ||
    source.children.some((child) => child.type === "text" && child.fieldInstruction !== undefined) ||
    !matchesProvenance(source)
  ) {
    return undefined;
  }
  const patched = source.sourceTextPatch
    ? isPlainText(source.children) &&
      withPatchedText(source.sourceXml, source.children)
    : { xml: source.sourceXml, runs: source.children };
  if (!patched) {
    return undefined;
  }
  // The markup as it stands, and the runs it spells.
  const { xml, runs: old } = patched;
  const markup = readMarkup(xml, old);
  const units = markup && unitsOf(markup, old);
  if (!units) {
    return undefined;
  }
  const original = old.map(shownText).join("");
  if (original === text) {
    return undefined;
  }

  // The same smallest difference the editor's distribution works from.
  let start = 0;
  const limit = Math.min(original.length, text.length);
  while (start < limit && original[start] === text[start]) {
    start += 1;
  }
  let tail = 0;
  while (
    tail < limit - start &&
    original[original.length - 1 - tail] === text[text.length - 1 - tail]
  ) {
    tail += 1;
  }
  // Never between the two halves of one character.
  const unit = (index: number): number => original.charCodeAt(index);
  if (start > 0 && unit(start - 1) >= 0xd800 && unit(start - 1) <= 0xdbff) {
    start -= 1;
  }
  if (
    tail > 0 &&
    unit(original.length - tail) >= 0xdc00 &&
    unit(original.length - tail) <= 0xdfff
  ) {
    tail -= 1;
  }
  const texts = old.map(shownText);
  const offsets: number[] = [];
  let offset = 0;
  for (const value of texts) {
    offsets.push(offset);
    offset += value.length;
  }
  const ends = texts.map((value, index) => offsets[index]! + value.length);
  // Only text that is not kept is changed.
  const editable = units.map(({ piece }) => piece !== undefined && !piece.kept);
  const touchesKept = (from: number, to: number): boolean =>
    texts.some((value, index) =>
      !editable[index] && value !== "" && offsets[index]! < to && ends[index]! > from);
  const change = clearOf(touchesKept, original, text, {
    start,
    end: original.length - tail,
  });
  start = change.start;
  const end = change.end;
  const typed = text.slice(start, end + text.length - original.length);
  if (NOT_WRITTEN_AS_TEXT.test(typed)) {
    return undefined;
  }

  if (!markup.mixed && markup.pieces.length === 0) {
    const empty = old[0]!;
    return empty.type === "text"
      ? fillEmpty(source, empty, target, markup, xml, text)
      : undefined;
  }
  if (!markup.mixed && text.length === 0) {
    return emptyAll(source, units, target, markup, xml);
  }

  if (touchesKept(start, end)) {
    // Word would work the result of a field out again, and fill a control
    // from its data or its placeholder, over what was typed there. Only what
    // makes it do so is taken out; the text and all else stay as they are.
    const release = units.find((_unit, index) =>
      !editable[index] && texts[index] !== "" &&
      offsets[index]! < end && ends[index]! > start)?.piece?.kept?.release;
    return release && editParagraphSourceText(
      {
        ...source,
        children: old,
        sourceXml: released(xml, release),
        sourceTextPatch: undefined,
        sourceRunProvenance: provenanceOf(old.filter((child) => child.type === "text")),
      },
      target,
      text,
      insertedStyle,
      preserveTextRevisions,
      // What replaces its text stays where that text stood.
      true
    );
  }
  const clamp = (value: number, length: number): number =>
    Math.max(0, Math.min(length, value));
  const before = texts.map((value, index) =>
    value.slice(0, clamp(start - offsets[index]!, value.length))
  );
  const after = texts.map((value, index) =>
    value.slice(clamp(end - offsets[index]!, value.length))
  );
  const typedHere = typedTokens(typed);

  // At the edge of a pending insertion, newly typed text belongs outside the revision.
  if (typed && start === end && markup.insertions.size) {
    const insertionAt = (index: number): XmlElementRange | undefined =>
      markup.insertions.get(units[index]?.piece?.element.start ?? -1);
    for (const [index, { child, piece }] of units.entries()) {
      const insertion = insertionAt(index);
      if (!insertion || !editable[index] || child.type !== "text") continue;
      const atStart = start === offsets[index] && insertionAt(index - 1) !== insertion;
      const atEnd = start === ends[index] && insertionAt(index + 1) !== insertion;
      if (!atStart && !atEnd) continue;
      const newRuns = runsFor(typedHere, child);
      const runs = old.slice();
      runs.splice(atStart ? index : index + 1, 0, ...newRuns);
      if (!sameFormatting(runs, target)) continue;
      const props = markup.runProperties.get(piece!.element.parentStart!) ?? "";
      const at = atStart ? insertion.start : insertion.end;
      const next = xml.slice(0, at) + `<w:r>${props}${write(typedHere, "<w:t>")}</w:r>` + xml.slice(at);
      return finished(source, markup, units, next, runs, text);
    }
  }

  // With nothing else left to type in, the first run to lose its text stays.
  const lastText =
    markup.mixed &&
    typed.length === 0 &&
    !units.some((_unit, index) => editable[index] && before[index]! + after[index]!)
      ? editable.findIndex((value, index) => value && texts[index] !== "")
      : -1;

  const planFor = (receiver?: { index: number; where: Where }): Plan => ({
    tokens: units.map(({ piece }, index) => {
      if (!editable[index] || !piece) {
        return undefined;
      }
      const receives = receiver?.index === index ? receiver.where : undefined;
      if (piece.kind === "text") {
        if (index === lastText) {
          return [{ kind: "text", text: "" }];
        }
        return joined([
          { kind: "text", text: before[index]! },
          ...(receives === "in" ? typedHere : []),
          { kind: "text", text: after[index]! },
        ]);
      }
      const stays: Token[] =
        before[index]!.length + after[index]!.length > 0
          ? [
              {
                kind: "character",
                text: piece.text,
                keep: xml.slice(piece.element.start, piece.element.end),
              },
            ]
          : [];
      return receives === "after"
        ? [...stays, ...joined(typedHere)]
        : receives === "before"
          ? [...joined(typedHere), ...stays]
          : receives === "instead"
            ? joined(typedHere)
            : stays;
    }),
  });
  const runsOf = ({ tokens, added }: Plan): ParagraphChildNode[] => {
    const runs = units.flatMap(({ child }, index) => {
      const own = tokens[index];
      return [
        ...(added?.index === index ? added.runs : []),
        ...(own && child.type === "text" ? runsFor(own, child) : [child]),
      ];
    });
    return added?.index === units.length ? [...runs, ...added.runs] : runs;
  };

  let plan: Plan | undefined;
  if (typed.length === 0) {
    const removal = planFor();
    plan = sameFormatting(runsOf(removal), target) ? removal : undefined;
  } else if (
    !markup.mixed &&
    insertedStyle === undefined &&
    start === 0 &&
    end === original.length
  ) {
    // All of the text is replaced and nothing says what the new text should
    // look like: it takes the formatting of the text that stood first.
    const first = units.findIndex(({ piece }) => piece?.kind === "text");
    plan = planFor(
      first >= 0 ? { index: first, where: "in" } : { index: 0, where: "instead" }
    );
  } else {
    // Prefer the affected run for replacements so annotations still enclose
    // the new text even when the preceding run has identical formatting.
    const receivers: Array<{ index: number; where: Where }> = [];
    const consider = (index: number, where: Where): void => {
      if (!editable[index]) return;
      // A replacement just after another author's insertion belongs to
      // the adjacent plain run, even when the two share their formatting.
      if (markup.insertions.has(units[index]!.piece!.element.start) &&
          ends[index]! <= start) return;
      if (!receivers.some((r) => r.index === index && r.where === where)) {
        receivers.push({ index, where });
      }
    };
    for (const kind of ["text", "character"] as const) {
      const each = (visit: (index: number, from: number, to: number) => void): void =>
        units.forEach(({ piece }, index) => {
          if (piece?.kind === kind) visit(index, offsets[index]!, ends[index]!);
        });
      if (inheritReplacedRun && start < end) {
        const affected = units.findIndex(({ piece }, i) =>
          piece?.kind === kind && offsets[i]! <= start && start < ends[i]!
        );
        if (affected >= 0) consider(affected, kind === "text" ? "in" : "instead");
      }
      each((index, from, to) => {
        if (from === to && from === start) consider(index, "in");
      });
      each((index, from, to) => {
        if (from < start && start <= to) consider(index, kind === "text" ? "in" : "after");
      });
      each((index, from, to) => {
        if (from < end && to > start) consider(index, kind === "text" ? "in" : "instead");
      });
      each((index, from, to) => {
        if (from <= end && end < to) consider(index, kind === "text" ? "in" : "before");
      });
    }
    const plans = [
      ...receivers.map(planFor),
      ...runsBeside(units, markup, source, insertedStyle, typedHere, (index) =>
        ends.slice(0, index).every((to) => to <= end) &&
        offsets.slice(index).every((from) => from >= start)
      ).map((added) => ({ ...planFor(), added })),
    ];
    // Text typed beside what is kept does not become part of it, so it does
    // not take its link; and where nothing says what the text should look
    // like, it only has to stand in the right place.
    const ways: Compared[] = markup.mixed
      ? [
          { style: true, link: true },
          { style: true, link: false },
          ...(insertedStyle ? [] : [{ style: false, link: false }]),
        ]
      : [{ style: true, link: true }];
    for (const compared of ways) {
      plan ??= plans.find((candidate) =>
        sameFormatting(runsOf(candidate), target, compared)
      );
    }
  }
  if (!plan) {
    return undefined;
  }

  const changes: Array<{ start: number; end: number; xml: string }> = [];
  units.forEach(({ piece }, index) => {
    const tokens = plan.tokens[index];
    if (!piece || !tokens) return;
    const unchanged =
      tokens.length === 1 &&
      tokens[0]!.kind === piece.kind &&
      tokens[0]!.text === piece.text;
    if (!unchanged) {
      changes.push({
        start: piece.element.start,
        end: piece.element.end,
        xml: write(
          tokens,
          piece.kind === "text" ? openTagOf(piece.element) : "<w:t>"
        ),
      });
    }
  });
  if (plan.added) {
    const { at, properties } = plan.added;
    changes.push({
      start: at,
      end: at,
      xml: `<w:r>${properties}${write(typedHere, "<w:t>")}</w:r>`,
    });
  }
  let next = xml;
  for (const change of changes.sort((a, b) => b.start - a.start)) {
    next = next.slice(0, change.start) + change.xml + next.slice(change.end);
  }
  return finished(source, markup, units, next, runsOf(plan), text);
}
