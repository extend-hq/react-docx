import { diffArrays } from "diff";
import {
  scanBalancedXml,
  escapeXmlText,
  decodeXmlText,
  type XmlElementRange,
} from "@extend-ai/react-docx-editor-ops";

export interface RevisionAuthor {
  /** Name Word displays for each revision. Defaults to "Assistant". */
  author?: string;
  /** ISO timestamp for the revisions. Defaults to the time of the edit. */
  date?: string;
}
type Mark = "ins" | "del";
type Element = XmlElementRange;

export function xmlTree(xml: string) {
  const scan = scanBalancedXml(xml);
  if (scan.malformed)
    throw new Error("Cannot record revisions in malformed Word markup.");
  const children = new Map<number | undefined, Element[]>();
  for (const el of scan.elements) {
    const siblings = children.get(el.parentStart);
    if (siblings) siblings.push(el);
    else children.set(el.parentStart, [el]);
  }
  const root = children.get(undefined)?.[0];
  if (!root) throw new Error("Missing Word document element.");
  return {
    root,
    elements: scan.elements,
    children: (el: Element) => children.get(el.start) ?? [],
    raw: (el: Element) => xml.slice(el.start, el.end),
    inner: (el: Element) => xml.slice(el.openEnd, el.closeStart),
  };
}
type Tree = ReturnType<typeof xmlTree>;
const open = (el: Element) => el.openTag.replace(/\s*\/>$/, ">");
const inside = (el: Element, content: string) =>
  open(el) + content + `</${el.tagName}>`;
const attr = (s: string) => escapeXmlText(s).replace(/"/g, "&quot;");

export function revisionWriter(
  parts: Iterable<string>,
  author: RevisionAuthor
) {
  let next = 0;
  const ids = new Set<number>();
  for (const xml of parts) {
    for (const match of xml.matchAll(/\bw:id\s*=\s*(["'])(\d+)\1/g)) {
      const id = Number(match[2]);
      ids.add(id);
      if (id < 0x7fffffff) next = Math.max(next, id + 1);
    }
  }
  function takeId() {
    while (ids.has(next)) next = next === 0x7fffffff ? 0 : next + 1;
    const id = next;
    ids.add(id);
    next = next === 0x7fffffff ? 0 : next + 1;
    return id;
  }
  const date = new Date(author.date ?? Date.now()).toISOString();
  return (tag: string, contents?: string) => {
    const attributes = ` w:id="${takeId()}" w:author="${attr(
      author.author ?? "Assistant"
    )}" w:date="${date}"`;
    return contents === undefined
      ? `<w:${tag}${attributes}/>`
      : `<w:${tag}${attributes}>${contents}</w:${tag}>`;
  };
}
export type Writer = ReturnType<typeof revisionWriter>;

interface Piece {
  key: string;
  xml: string;
  run?: Element;
  props: string;
  wrapper?: Element;
  text?: string;
}
function pieces(tree: Tree): Piece[] {
  const result: Piece[] = [];
  function visit(el: Element, wrapper?: Element) {
    if (el.tagName === "w:pPr") return;
    if (el.tagName === "w:hyperlink" && !wrapper) {
      for (const child of tree.children(el)) visit(child, el);
      return;
    }
    if (el.tagName !== "w:r") {
      const xml = tree.raw(el);
      result.push({ key: xml, xml, props: "", wrapper });
      return;
    }
    const children = tree.children(el);
    const properties = children.find((c) => c.tagName === "w:rPr");
    const props = properties ? tree.raw(properties) : "";
    const prefix = (wrapper?.openTag ?? "") + el.openTag + props;
    for (const child of children) {
      if (child === properties) continue;
      if (child.tagName === "w:t") {
        const text = decodeXmlText(tree.inner(child));
        for (const word of text.match(
          /[\p{L}\p{N}\p{M}_]+|\s+|[^\s\p{L}\p{N}\p{M}_]+/gu
        ) ?? []) {
          result.push({
            key: prefix + "\0" + word,
            text: word,
            xml: "",
            run: el,
            props,
            wrapper,
          });
        }
      } else {
        const xml = tree.raw(child);
        result.push({ key: prefix + "\0" + xml, xml, run: el, props, wrapper });
      }
    }
  }
  for (const el of tree.children(tree.root)) visit(el);
  return result;
}

function writePieces(
  items: Piece[],
  mark: Mark | undefined,
  writer: Writer
): string {
  let xml = "";
  for (let i = 0; i < items.length; ) {
    const wrapper = items[i]!.wrapper;
    let group = "";
    let runs = "";
    const flush = () => {
      if (runs) group += mark ? writer(mark, runs) : runs;
      runs = "";
    };
    do {
      const piece = items[i]!;
      if (!piece.run) {
        if (
          mark &&
          !/^<w:(bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|permStart|permEnd|proofErr)\b/.test(
            piece.xml
          )
        ) {
          throw new Error(
            "This edit would replace embedded Word markup that cannot be tracked safely."
          );
        }
        runs += piece.xml;
        i++;
        continue;
      }
      let body = "";
      let text = "";
      const flushText = () => {
        if (!text) return;
        const tag = mark === "del" ? "w:delText" : "w:t";
        body += `<${tag} xml:space="preserve">${escapeXmlText(text)}</${tag}>`;
        text = "";
      };
      do {
        const unit = items[i++]!;
        if (unit.text !== undefined) text += unit.text;
        else {
          flushText();
          body +=
            mark === "del" && /^<w:instrText\b/.test(unit.xml)
              ? unit.xml
                  .replace(/^<w:instrText\b/, "<w:delInstrText")
                  .replace(/<\/w:instrText>$/, "</w:delInstrText>")
              : unit.xml;
        }
      } while (i < items.length && items[i]!.run === piece.run);
      flushText();
      runs += inside(piece.run, piece.props + body);
    } while (i < items.length && items[i]!.wrapper === wrapper);
    flush();
    xml += wrapper ? inside(wrapper, group) : group;
  }
  return xml;
}

function paragraphProperties(tree: Tree) {
  const el = tree.children(tree.root).find((x) => x.tagName === "w:pPr");
  return el ? tree.raw(el) : "";
}

export function revisedParagraph(
  before: string,
  after: string,
  writer: Writer
): string {
  if (before === after) return before;
  const from = xmlTree(before),
    to = xmlTree(after);
  let props = paragraphProperties(to);
  const original = paragraphProperties(from);
  if (original !== props) {
    const old = xmlTree(original || "<w:pPr/>");
    const previous = inside(
      old.root,
      old
        .children(old.root)
        .filter(
          (c) =>
            c.tagName !== "w:pPrChange" &&
            c.tagName !== "w:rPr" &&
            c.tagName !== "w:sectPr"
        )
        .map(old.raw)
        .join("")
    );
    const current = xmlTree(props || "<w:pPr/>");
    props = inside(
      current.root,
      current.inner(current.root) + writer("pPrChange", previous)
    );
  }
  const oldPieces = pieces(from);
  const newPieces = pieces(to);
  const parts = diffArrays(oldPieces, newPieces, {
    comparator: (a, b) => a.key === b.key,
  });
  let content = "";
  let oldIndex = 0,
    newIndex = 0;
  let oldStart = 0,
    newStart = 0;
  function flushChange() {
    content += writePieces(oldPieces.slice(oldStart, oldIndex), "del", writer);
    content += writePieces(newPieces.slice(newStart, newIndex), "ins", writer);
  }
  for (const [index, part] of parts.entries()) {
    const count = part.value.length;
    if (part.removed) oldIndex += count;
    else if (part.added) newIndex += count;
    else {
      // Keep the space between two replaced words inside the same revision.
      const internalSpace =
        index > 0 &&
        index < parts.length - 1 &&
        part.value.every((piece) => piece.text && /^\s+$/.test(piece.text));
      if (!internalSpace) {
        flushChange();
        content += writePieces(part.value, undefined, writer);
        oldStart = oldIndex + count;
        newStart = newIndex + count;
      }
      oldIndex += count;
      newIndex += count;
    }
  }
  flushChange();
  return inside(to.root, props + content);
}

export function markParagraphBreak(
  xml: string,
  mark: Mark,
  writer: Writer
): string {
  const tree = xmlTree(xml);
  const props = tree.children(tree.root).find((el) => el.tagName === "w:pPr");
  const rPr =
    props && tree.children(props).find((el) => el.tagName === "w:rPr");
  const revision = writer(mark);
  const markXml = rPr
    ? inside(rPr, revision + tree.inner(rPr))
    : "<w:rPr>" + revision + "</w:rPr>";
  if (rPr) return xml.slice(0, rPr.start) + markXml + xml.slice(rPr.end);
  if (!props)
    return inside(
      tree.root,
      "<w:pPr>" + markXml + "</w:pPr>" + tree.inner(tree.root)
    );
  const later = tree
    .children(props)
    .find((el) => el.tagName === "w:sectPr" || el.tagName === "w:pPrChange");
  const at = later?.start ?? props.closeStart;
  const inner = props.selfClosing
    ? markXml
    : xml.slice(props.openEnd, at) + markXml + xml.slice(at, props.closeStart);
  return (
    xml.slice(0, props.start) + inside(props, inner) + xml.slice(props.end)
  );
}

export function markBlock(xml: string, mark: Mark, writer: Writer): string {
  const tree = xmlTree(xml);
  if (tree.root.tagName === "w:p") {
    return inside(
      tree.root,
      paragraphProperties(tree) + writePieces(pieces(tree), mark, writer)
    );
  }
  let result = xml;
  for (const row of tree
    .children(tree.root)
    .filter((el) => el.tagName === "w:tr")
    .reverse()) {
    const props = tree.children(row).find((el) => el.tagName === "w:trPr");
    const change = writer(mark);
    if (props)
      result =
        result.slice(0, props.start) +
        inside(props, tree.inner(props) + change) +
        result.slice(props.end);
    else {
      const at =
        tree.children(row).find((el) => el.tagName === "w:tc")?.start ??
        row.openEnd;
      result =
        result.slice(0, at) +
        "<w:trPr>" +
        change +
        "</w:trPr>" +
        result.slice(at);
    }
  }
  return result;
}

export function reviseTable(
  before: string,
  after: string,
  writer: Writer
): string {
  const old = xmlTree(before),
    next = xmlTree(after);
  function paragraphs(tree: Tree) {
    const found: Element[] = [];
    function visit(parent: Element) {
      for (const child of tree.children(parent)) {
        if (child.tagName === "w:p") found.push(child);
        else if (
          ["w:tr", "w:tc", "w:tbl", "w:sdt", "w:sdtContent"].includes(
            child.tagName
          )
        )
          visit(child);
      }
    }
    visit(tree.root);
    return found;
  }
  const a = paragraphs(old),
    b = paragraphs(next);
  if (a.length !== b.length)
    throw new Error("Cannot track a structural change inside a table cell.");
  let result = after;
  for (let i = b.length - 1; i >= 0; i--) {
    const el = b[i]!;
    const tracked = revisedParagraph(old.raw(a[i]!), next.raw(el), writer);
    result = result.slice(0, el.start) + tracked + result.slice(el.end);
  }
  return result;
}
