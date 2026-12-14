import type {
  ParagraphNode,
  TextRunNode,
  TextStyle,
} from "@extend-ai/react-docx-doc-model";
import {
  decodeXmlText,
  escapeXmlText,
  scanBalancedXml,
  setXmlAttribute,
  xmlAttribute,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";

/**
 * Markup whose text is not changed by rewriting a `w:t` where it stands:
 * compound revisions,
 * fields and content controls (their text is worked out from something else),
 * note references, and embedded content with paragraphs of its own. A
 * paragraph that holds any of these is edited the way it was before.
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
  "w:fldChar",
  "w:instrText",
  "w:sdt",
  "w:footnoteReference",
  "w:endnoteReference",
  "w:drawing",
  "w:pict",
  "w:object",
  "w:ruby",
  "w:subDoc",
  "w:altChunk",
  "mc:AlternateContent",
]);

/** Elements that may stand between a paragraph and its runs. */
const RUN_WRAPPERS = new Set([
  "w:hyperlink",
  "w:smartTag",
  "w:customXml",
  "w:dir",
  "w:bdo",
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

/**
 * One stretch of the paragraph's text and the element that holds it. The
 * document model has one run for each, in the same order.
 */
interface Piece {
  /** A `w:t`, or an element that stands for a single character. */
  kind: "text" | "character";
  text: string;
  element: XmlElementRange;
}

interface Markup {
  root: XmlElementRange;
  pieces: Piece[];
  /** Every `w:t` in a run, with or without text. */
  textElements: Array<{ element: XmlElementRange; run: XmlElementRange }>;
  insertions: Map<number, XmlElementRange>;
  /** The run properties of the paragraph mark, as written. */
  markProperties: string;
  /** The run properties of a run, as written. */
  runProperties: Map<number, string>;
  /** For each named bookmark, how many pieces stand before its start. */
  bookmarks: number[];
}

/** What a piece becomes: text, a character element, or markup kept as it is. */
interface Token {
  kind: "text" | "character";
  text: string;
  keep?: string;
}

type Where = "in" | "after" | "before" | "instead";

function readMarkup(xml: string): Markup | undefined {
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
  let skippedEnd = -1;
  for (const element of scan.elements) {
    if (element.start < skippedEnd) continue;
    const parent = element.parentStart === undefined ? undefined : byStart.get(element.parentStart);
    const textRevision = parent?.tagName === "w:p" || parent?.tagName === "w:hyperlink";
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
    if (NOT_EDITED_IN_PLACE.has(element.tagName) && insertion !== element) {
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
  const textElements: Markup["textElements"] = [];
  const runProperties = new Map<number, string>();
  const bookmarks: number[] = [];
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
    if (element.tagName === "w:bookmarkStart") {
      if (xmlAttribute(element.openTag, "w:name") !== undefined) {
        bookmarks.push(pieces.length);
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
        if (!RUN_WRAPPERS.has(above.tagName) && insertions.get(above.start) !== above) {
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
    if (element.tagName === "w:t") {
      const content = element.selfClosing
        ? ""
        : xml.slice(element.openEnd, element.closeStart);
      if (content.includes("<")) {
        return undefined;
      }
      const text = decodeXmlText(content);
      textElements.push({ element, run: parent });
      if (text.length > 0) {
        pieces.push({ kind: "text", text, element });
      }
      continue;
    }
    const character = CHARACTER_ELEMENTS.get(element.tagName);
    if (character !== undefined) {
      pieces.push({ kind: "character", text: character, element });
    }
  }
  return {
    root,
    pieces,
    textElements,
    insertions,
    markProperties,
    runProperties,
    bookmarks,
  };
}

/** Only expose text insertions whose visible runs still match the source. */
export function pendingTextInsertions(paragraph: ParagraphNode) {
  const xml = paragraph.sourceXml;
  if (!xml?.includes("<w:ins") || paragraph.sourceTextPatch || !isPlainText(paragraph.children)) return [];
  const markup = readMarkup(xml);
  if (!markup || !spells(markup.pieces, paragraph.children)) return [];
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

function styleKey(style: TextStyle | undefined): string {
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
function matchesProvenance(source: ParagraphNode, runs: TextRunNode[]): boolean {
  const provenance = source.sourceRunProvenance?.runs;
  return (
    provenance !== undefined &&
    provenance.length === runs.length &&
    runs.every((run, index) => {
      const from = provenance[index]!;
      return (
        from.noteReference === undefined &&
        from.link === run.link &&
        styleKey(from.style) === styleKey(run.style)
      );
    })
  );
}

/** True when the markup spells the runs: one piece a run, in order. */
function spells(pieces: Piece[], runs: TextRunNode[]): boolean {
  if (pieces.length === 0) {
    return runs.length === 1 && runs[0]!.text === "";
  }
  return (
    pieces.length === runs.length &&
    pieces.every((piece, index) => piece.text === runs[index]!.text)
  );
}

/** The formatting of each stretch of text, however it is cut into runs. */
function formatting(
  runs: TextRunNode[]
): Array<{ text: string; style: string; link: string | undefined }> {
  const stretches: ReturnType<typeof formatting> = [];
  for (const run of runs) {
    if (run.text.length === 0) {
      continue;
    }
    const style = styleKey(run.style);
    const last = stretches[stretches.length - 1];
    if (last && last.style === style && last.link === run.link) {
      last.text += run.text;
    } else {
      stretches.push({ text: run.text, style, link: run.link });
    }
  }
  return stretches;
}

function sameFormatting(
  runs: TextRunNode[],
  b: ReturnType<typeof formatting>
): boolean {
  const a = formatting(runs);
  return (
    a.length === b.length &&
    a.every(
      (stretch, index) =>
        stretch.text === b[index]!.text &&
        stretch.style === b[index]!.style &&
        stretch.link === b[index]!.link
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

function openTagOf(element: XmlElementRange): string {
  return element.selfClosing
    ? element.openTag.replace(/\s*\/>$/, ">")
    : element.openTag;
}

/**
 * An element with nothing in it, written the short way. The file is saved
 * with it that way in any case, and the markup held here should be what the
 * file says.
 */
function emptyTag(openTag: string): string {
  return openTag.replace(/\s*\/?>$/, "/>");
}

function write(tokens: Token[], firstOpenTag: string): string {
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
): { bookmarks?: unknown } | undefined {
  if (now.length !== was.length) {
    return undefined;
  }
  if (now.every((count, index) => count === was[index])) {
    return {};
  }
  const held = (source as { bookmarks?: unknown }).bookmarks;
  if (held === undefined) {
    return {};
  }
  if (!Array.isArray(held) || held.length !== was.length) {
    return undefined;
  }
  const bookmarks: unknown[] = [];
  for (let index = 0; index < held.length; index += 1) {
    const bookmark = held[index] as { childIndex?: unknown } | null;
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

function finished(
  source: ParagraphNode,
  from: Markup,
  xml: string,
  runs: TextRunNode[],
  text: string
): ParagraphNode | undefined {
  // Read back what was written. The markup has to spell the new runs exactly
  // as it spelled the old ones, or the edit is not made this way.
  const written = readMarkup(xml);
  if (
    !written ||
    !spells(written.pieces, runs) ||
    runs.map((run) => run.text).join("") !== text
  ) {
    return undefined;
  }
  const bookmarks = countedBookmarks(source, from.bookmarks, written.bookmarks);
  if (!bookmarks) {
    return undefined;
  }
  const old = source.children as TextRunNode[];
  const sameRuns =
    runs.length === old.length &&
    runs.every(
      (run, index) =>
        run.link === old[index]!.link &&
        styleKey(run.style) === styleKey(old[index]!.style)
    );
  return {
    ...source,
    ...bookmarks,
    children: runs,
    sourceXml: xml,
    sourceTextPatch: undefined,
    sourceRunProvenance: sameRuns
      ? source.sourceRunProvenance
      : provenanceOf(runs),
  };
}

/** Typing into a paragraph that holds no text. */
function fillEmpty(
  source: ParagraphNode,
  empty: TextRunNode,
  target: ReturnType<typeof formatting>,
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
  return finished(source, markup, next, runs, text);
}

/** Deleting all of a paragraph's text. */
function emptyAll(
  source: ParagraphNode,
  old: TextRunNode[],
  target: TextRunNode[],
  markup: Markup,
  xml: string
): ParagraphNode | undefined {
  const empty = target.length === 1 ? target[0]! : undefined;
  if (!empty || empty.text !== "") {
    return undefined;
  }
  // The caret keeps the formatting of the text that stood first. An empty
  // text element stays in that run, so that text typed next goes back into
  // the same run.
  const kept = markup.pieces.find(
    (_piece, index) =>
      old[index]!.link === empty.link &&
      styleKey(old[index]!.style) === styleKey(empty.style)
  );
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
  return finished(source, markup, next, [empty], "");
}

/**
 * A paragraph whose text was changed before by a patch has markup that still
 * holds the text the file came with: the patch is applied when the file is
 * saved, a text element for each run, with a tab or a line break in the text
 * written as an element of its own. This writes the text the runs have now
 * into the markup in the same way, and gives the runs as the new markup
 * spells them, so that the markup can be edited further.
 */
function withPatchedText(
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
 * Changes a paragraph's text by rewriting the text elements of its original
 * markup and nothing else, so that everything around them is saved exactly as
 * the file had it: bookmarks, comment anchors, permission ranges, a page or
 * section break, properties the document model does not hold.
 *
 * `target` is what the editor's own distribution of the new text gave: the
 * runs it would show. The markup is changed only when it can be made to say
 * the same thing, which means the new text has to take the formatting of a
 * run that is already there, next to where it goes. Text in a formatting the
 * paragraph does not have yet needs a new run, and this returns nothing.
 *
 * The result is the paragraph a fresh read of the new markup would give: one
 * run for each text element that holds text and for each tab or break, in
 * order. Comment and bookmark positions are counted in those runs, so runs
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
  styleKeys = new WeakMap();
  if (
    !source.sourceXml ||
    (!preserveTextRevisions && (source.reviewContent?.length || /<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange)\b/.test(source.sourceXml))) ||
    // Only deleted runs may be left out of the visible text.
    source.reviewContent?.some(fragment => !/^<w:(?:del|moveFrom)\b/.test(fragment.sourceXml)) ||
    source.commentRanges?.length ||
    !isPlainText(source.children) ||
    !isPlainText(target)
  ) {
    return undefined;
  }
  if (!matchesProvenance(source, source.children)) {
    return undefined;
  }
  const patched = source.sourceTextPatch
    ? withPatchedText(source.sourceXml, source.children)
    : { xml: source.sourceXml, runs: source.children };
  if (!patched) {
    return undefined;
  }
  // The markup as it stands, and the runs it spells.
  const { xml, runs: old } = patched;
  const markup = readMarkup(xml);
  if (!markup || !spells(markup.pieces, old)) {
    return undefined;
  }
  const { pieces } = markup;
  const original = old.map((run) => run.text).join("");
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
  const end = original.length - tail;
  const typed = text.slice(start, text.length - tail);
  if (NOT_WRITTEN_AS_TEXT.test(typed)) {
    return undefined;
  }

  const shown = formatting(target);
  if (pieces.length === 0) {
    return fillEmpty(source, old[0]!, shown, markup, xml, text);
  }
  if (text.length === 0) {
    return emptyAll(source, old, target, markup, xml);
  }

  const offsets: number[] = [];
  let offset = 0;
  for (const piece of pieces) {
    offsets.push(offset);
    offset += piece.text.length;
  }
  const clamp = (value: number, length: number): number =>
    Math.max(0, Math.min(length, value));
  const before = pieces.map((piece, index) =>
    piece.text.slice(0, clamp(start - offsets[index]!, piece.text.length))
  );
  const after = pieces.map((piece, index) =>
    piece.text.slice(clamp(end - offsets[index]!, piece.text.length))
  );
  const typedHere = typedTokens(typed);

  // At the edge of a pending insertion, newly typed text belongs outside the revision.
  if (typed && start === end && markup.insertions.size) {
    for (const [index, piece] of pieces.entries()) {
      const insertion = markup.insertions.get(piece.element.start);
      if (!insertion) continue;
      const atStart = start === offsets[index] &&
        markup.insertions.get(pieces[index - 1]?.element.start ?? -1) !== insertion;
      const atEnd = start === offsets[index]! + piece.text.length &&
        markup.insertions.get(pieces[index + 1]?.element.start ?? -1) !== insertion;
      if (!atStart && !atEnd) continue;
      const newRuns = runsFor(typedHere, old[index]!);
      const runs = old.slice();
      runs.splice(atStart ? index : index + 1, 0, ...newRuns);
      if (!sameFormatting(runs, shown)) continue;
      const props = markup.runProperties.get(piece.element.parentStart!) ?? "";
      const at = atStart ? insertion.start : insertion.end;
      const next = xml.slice(0, at) + `<w:r>${props}${write(typedHere, "<w:t>")}</w:r>` + xml.slice(at);
      return finished(source, markup, next, runs, text);
    }
  }

  const planFor = (receiver?: { index: number; where: Where }): Token[][] =>
    pieces.map((piece, index) => {
      const receives = receiver?.index === index ? receiver.where : undefined;
      if (piece.kind === "text") {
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
    });
  const runsOf = (plan: Token[][]): TextRunNode[] =>
    plan.flatMap((tokens, index) => runsFor(tokens, old[index]!));

  let plan: Token[][] | undefined;
  if (typed.length === 0) {
    const removal = planFor();
    plan = sameFormatting(runsOf(removal), shown) ? removal : undefined;
  } else if (
    insertedStyle === undefined &&
    start === 0 &&
    end === original.length
  ) {
    // All of the text is replaced and nothing says what the new text should
    // look like: it takes the formatting of the text that stood first.
    const first = pieces.findIndex((piece) => piece.kind === "text");
    plan = planFor(
      first >= 0 ? { index: first, where: "in" } : { index: 0, where: "instead" }
    );
  } else {
    // Prefer the affected run for replacements so annotations still enclose
    // the new text even when the preceding run has identical formatting.
    const receivers: Array<{ index: number; where: Where }> = [];
    const consider = (index: number, where: Where): void => {
      // A replacement just after another author's insertion belongs to
      // the adjacent plain run, even when the two share their formatting.
      if (markup.insertions.has(pieces[index]!.element.start) &&
          offsets[index]! + pieces[index]!.text.length <= start) return;
      if (!receivers.some((r) => r.index === index && r.where === where)) {
        receivers.push({ index, where });
      }
    };
    for (const kind of ["text", "character"] as const) {
      if (inheritReplacedRun && start < end) {
        const affected = pieces.findIndex((piece, i) =>
          piece.kind === kind && offsets[i]! <= start && start < offsets[i]! + piece.text.length
        );
        if (affected >= 0) consider(affected, kind === "text" ? "in" : "instead");
      }
      pieces.forEach((piece, index) => {
        const from = offsets[index]!;
        if (piece.kind === kind && from < start && start <= from + piece.text.length) {
          consider(index, kind === "text" ? "in" : "after");
        }
      });
      pieces.forEach((piece, index) => {
        const from = offsets[index]!;
        if (piece.kind === kind && from < end && from + piece.text.length > start) {
          consider(index, kind === "text" ? "in" : "instead");
        }
      });
      pieces.forEach((piece, index) => {
        const from = offsets[index]!;
        if (piece.kind === kind && from <= end && end < from + piece.text.length) {
          consider(index, kind === "text" ? "in" : "before");
        }
      });
    }
    for (const receiver of receivers) {
      const candidate = planFor(receiver);
      if (sameFormatting(runsOf(candidate), shown)) {
        plan = candidate;
        break;
      }
    }
  }
  if (!plan) {
    return undefined;
  }

  let next = xml;
  for (let index = pieces.length - 1; index >= 0; index -= 1) {
    const piece = pieces[index]!;
    const tokens = plan[index]!;
    const unchanged =
      tokens.length === 1 &&
      tokens[0]!.kind === piece.kind &&
      tokens[0]!.text === piece.text;
    if (!unchanged) {
      next =
        next.slice(0, piece.element.start) +
        write(
          tokens,
          piece.kind === "text" ? openTagOf(piece.element) : "<w:t>"
        ) +
        next.slice(piece.element.end);
    }
  }
  return finished(source, markup, next, runsOf(plan), text);
}
