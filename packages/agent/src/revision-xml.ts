import type { DocNode, TableCellNode, TableNode } from "@extend-ai/react-docx-doc-model";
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
export type Tree = ReturnType<typeof xmlTree>;
const open = (el: Element) => el.openTag.replace(/\s*\/>$/, ">");
export const inside = (el: Element, content: string) =>
  open(el) + content + `</${el.tagName}>`;
const attr = (s: string) => escapeXmlText(s).replace(/"/g, "&quot;");

const runContainers = new Set([
  "w:ins", "w:moveTo", "w:hyperlink", "w:smartTag", "w:customXml",
  "w:dir", "w:bdo", "w:sdt", "w:sdtContent",
]);
const characters = new Map([
  ["w:tab", "\t"], ["w:br", "\n"], ["w:cr", "\n"],
  ["w:noBreakHyphen", "\u2011"], ["w:softHyphen", "\u00ad"],
]);

/** Only current run content contributes to the offsets used by the editor. */
export function visibleRuns(tree: Tree) {
  let text = "";
  const anchors: string[] = [];
  const anchor = (xml: string) => anchors.push(text.length + ":" + xml);
  const runs: {
    el: Element;
    properties?: Element;
    link?: Element;
    start: number;
    end: number;
    parts: { el: Element; text: string }[];
  }[] = [];
  function visit(parent: Element, link?: Element) {
    for (const el of tree.children(parent)) {
      if (runContainers.has(el.tagName)) {
        if (el.tagName !== "w:hyperlink") anchor(el.openTag);
        visit(el, el.tagName === "w:hyperlink" ? el : link);
        if (el.tagName !== "w:hyperlink") anchor(el.tagName);
      } else if (el.tagName === "w:r") {
        const start = text.length;
        let properties: Element | undefined;
        const parts = [];
        for (const child of tree.children(el)) {
          if (child.tagName === "w:rPr") {
            properties = child;
            continue;
          }
          const value = child.tagName === "w:t"
            ? decodeXmlText(tree.inner(child))
            : characters.get(child.tagName) ?? "";
          if (child.tagName !== "w:t") anchor(tree.raw(child));
          parts.push({ el: child, text: value });
          text += value;
        }
        if (text.length > start) runs.push({ el, properties, link, start, end: text.length, parts });
      } else if (el.tagName !== "w:pPr") {
        anchor(tree.raw(el));
      }
    }
  }
  visit(tree.root);
  return { text, runs, anchors };
}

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
  const write = (tag: string, contents?: string) => {
    // A grid revision is a markup ID, without the author and date attributes.
    let attributes = ` w:id="${takeId()}"`;
    if (tag !== "tblGridChange")
      attributes += ` w:author="${attr(author.author ?? "Assistant")}" w:date="${date}"`;
    return contents === undefined
      ? `<w:${tag}${attributes}/>`
      : `<w:${tag}${attributes}>${contents}</w:${tag}>`;
  };
  return Object.assign(write, { cellBlocks: new WeakMap<TableCellNode, DocNode[]>() });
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

function commentMarker(piece: Piece): boolean {
  return /^<w:comment(?:RangeStart|RangeEnd|Reference)\b/.test(piece.xml);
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
      // A new annotation must survive independently of the inserted text.
      if (mark === "ins" && commentMarker(piece)) {
        flush();
        group += piece.run ? inside(piece.run, piece.props + piece.xml) : piece.xml;
        i++;
        continue;
      }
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
      } while (i < items.length && items[i]!.run === piece.run &&
        !(mark === "ins" && commentMarker(items[i]!)));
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

/** A range edit can split a run, but never moves existing revision boundaries. */
function trackSourceFormatting(from: Tree, to: Tree, props: string, writer: Writer) {
  const before = visibleRuns(from);
  const after = visibleRuns(to);
  if (before.text !== after.text || before.anchors.length !== after.anchors.length ||
      before.anchors.some((anchor, i) => anchor !== after.anchors[i])) return;
  const updates: { start: number; end: number; current: string; previous: string }[] = [];
  let index = 0;
  for (const run of after.runs) {
    while (before.runs[index] && before.runs[index]!.end <= run.start) index++;
    const old = before.runs[index];
    if (!old || old.end < run.end) return;
    if (old.link?.openTag !== run.link?.openTag && !before.anchors.length) return;
    const previous = old.properties ? from.raw(old.properties) : "";
    const current = run.properties ? to.raw(run.properties) : "";
    if (current === previous) continue;
    // Word has a single prior state per set of properties.
    if (current.includes("<w:rPrChange")) continue;
    if (previous.includes("<w:rPrChange")) return;
    updates.push({
      start: run.properties?.start ?? run.el.openEnd,
      end: run.properties?.end ?? run.el.openEnd,
      current, previous,
    });
  }
  const properties = to.children(to.root).find(el => el.tagName === "w:pPr");
  let cursor = properties?.end ?? to.root.openEnd;
  const xml = to.raw(to.root);
  let body = (properties ? xml.slice(to.root.openEnd, properties.start) : "") + props;
  for (const { start, end, current, previous } of updates) {
    const tree = xmlTree(current || "<w:rPr/>");
    body += xml.slice(cursor, start) + inside(tree.root,
      tree.inner(tree.root) + writer("rPrChange", previous || "<w:rPr/>")
    );
    cursor = end;
  }
  return inside(to.root, body + xml.slice(cursor, to.root.closeStart));
}

function trackFormatting(from: Piece[], to: Piece[], writer: Writer): string | undefined {
  if (
    from.some((p) => !p.text) ||
    to.some((p) => !p.text) ||
    from.map((p) => p.text).join("") !== to.map((p) => p.text).join("")
  )
    return;
  let xml = "",
    i = 0,
    j = 0,
    left = 0,
    right = 0;
  while (i < from.length && j < to.length) {
    const a = from[i]!,
      b = to[j]!;
    if (a.wrapper?.openTag !== b.wrapper?.openTag) return;
    let body = "";
    do {
      const original = from[i]!.text!,
        current = to[j]!.text!;
      const count = Math.min(original.length - left, current.length - right);
      body += current.slice(right, right + count);
      left += count;
      right += count;
      if (left === original.length) {
        i++;
        left = 0;
      }
      if (right === current.length) {
        j++;
        right = 0;
      }
    } while (
      i < from.length &&
      j < to.length &&
      from[i]!.run === a.run &&
      to[j]!.run === b.run
    );
    let props = b.props;
    if (a.props !== b.props) {
      if (a.props.includes("<w:rPrChange") || b.props.includes("<w:rPrChange")) return;
      const current = xmlTree(b.props || "<w:rPr/>");
      props = inside(
        current.root,
        current.inner(current.root) + writer("rPrChange", a.props || "<w:rPr/>")
      );
    }
    const run = inside(
      b.run!,
      props + '<w:t xml:space="preserve">' + escapeXmlText(body) + "</w:t>"
    );
    xml += b.wrapper ? inside(b.wrapper, run) : run;
  }
  return xml;
}

/** Only coarsen plain text. Bookmarks, links and earlier revisions must stay in place. */
function paragraphRewritten(
  parts: { added?: boolean; removed?: boolean; value: Piece[] }[]
): boolean {
  let kept = 0;
  let removed = 0;
  let added = 0;
  for (const part of parts) {
    for (const piece of part.value) {
      if (part.added && commentMarker(piece)) continue;
      if (piece.text === undefined || piece.wrapper || piece.props.includes("<w:rPrChange")) return false;
      if (!/^[\p{L}\p{M}\p{N}_]/u.test(piece.text)) continue;
      if (part.removed) removed++;
      else if (part.added) added++;
      else kept++;
    }
  }
  // Require a majority of both versions to change. Keep short local edits precise.
  return removed > kept && added > kept && Math.max(removed, added) >= 3;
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
  if (original !== props && !props.includes("<w:pPrChange")) {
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
  const formatted = trackSourceFormatting(from, to, props, writer);
  if (formatted !== undefined) return formatted;
  const oldPieces = pieces(from);
  const newPieces = pieces(to);
  if (
    after.includes("<w:commentRangeStart") &&
    !before.includes("<w:commentRangeStart") &&
    oldPieces.map((p) => p.text).join("") === newPieces.map((p) => p.text).join("")
  )
    return after;
  const formatting = trackFormatting(oldPieces, newPieces, writer);
  if (formatting !== undefined) return inside(to.root, props + formatting);
  const parts = diffArrays(oldPieces, newPieces, {
    comparator: (a, b) => a.key === b.key,
  });
  if (paragraphRewritten(parts)) {
    return inside(
      to.root,
      props +
        writePieces(oldPieces, "del", writer) +
        writePieces(newPieces, "ins", writer)
    );
  }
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

interface MarkedBlock {
  node: DocNode;
  mark?: Mark;
  xml: string;
  changed: boolean;
}

export function markBlockBreaks(order: MarkedBlock[], writer: Writer) {
  for (let start = 0; start < order.length; ) {
    const { mark, node } = order[start]!;
    if (!mark || node.type !== "paragraph") {
      start++;
      continue;
    }
    let end = start + 1;
    while (
      end < order.length &&
      order[end]!.mark === mark &&
      order[end]!.node.type === "paragraph"
    )
      end++;
    // A break can merge two paragraphs only when there is a paragraph on its other side.
    const endsBeforeTableOrEnd = order[end]?.node.type !== "paragraph";
    const offset =
      endsBeforeTableOrEnd &&
      start > 0 &&
      order[start - 1]!.node.type === "paragraph" &&
      !order[start - 1]!.mark
        ? -1
        : 0;
    for (let i = start; i < end; i++) {
      const target = order[i + offset]!;
      target.xml = markParagraphBreak(target.xml, mark, writer);
      target.changed = true;
    }
    start = end;
  }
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
    result =
      result.slice(0, row.start) +
      markMember(tree.raw(row), "tr", mark, writer) +
      result.slice(row.end);
  }
  return result;
}

function markMember(xml: string, tag: "tr" | "tc", mark: Mark, writer: Writer) {
  const original = xmlTree(xml);
  for (const p of original.elements.filter((el) => el.tagName === "w:p").reverse()) {
    const source = original.raw(p);
    if (
      /<w:(?:ins|del|fldChar|sdt|drawing|pict|object|commentReference|instrText)\b/.test(
        source
      )
    )
      continue;
    const para = xmlTree(source);
    if (
      para
        .children(para.root)
        .some((c) => !["w:pPr", "w:r", "w:hyperlink"].includes(c.tagName))
    )
      continue;
    xml = xml.slice(0, p.start) + markBlock(source, mark, writer) + xml.slice(p.end);
  }
  const tree = xmlTree(xml);
  const name = "w:" + tag + "Pr";
  const props = tree.children(tree.root).find((el) => el.tagName === name);
  const change = writer(tag === "tr" ? mark : mark === "ins" ? "cellIns" : "cellDel");
  if (props)
    return (
      xml.slice(0, props.start) +
      inside(props, tree.inner(props) + change) +
      xml.slice(props.end)
    );
  const at =
    tag === "tr"
      ? tree.children(tree.root).find((el) => el.tagName === "w:tc")?.start ??
        tree.root.openEnd
      : tree.root.openEnd;
  return xml.slice(0, at) + "<" + name + ">" + change + "</" + name + ">" + xml.slice(at);
}

type XmlPatch = { start: number; end: number; xml: string };
const structureMarks = new Set(["w:ins", "w:del", "w:cellIns", "w:cellDel", "w:cellMerge"]);

/** Capture each previous property set without nesting row or cell revisions in it. */
function tablePropertyChanges(
  old: Tree,
  prior: Element,
  next: Tree,
  current: Element,
  writer: Writer,
  columns?: string
): XmlPatch[] {
  const tags = current.tagName === "w:tbl" ? ["tblPr", "tblGrid"] :
    current.tagName === "w:tr" ? ["trPr"] : ["tcPr"];
  const patches: XmlPatch[] = [];
  for (const tag of tags) {
    const name = "w:" + tag;
    const from = old.children(prior).find((el) => el.tagName === name);
    const to = next.children(current).find((el) => el.tagName === name);
    const grid = tag === "tblGrid" ? columns : undefined;
    const before = from ? old.raw(from) : "";
    const after = to ? next.raw(to) : "";
    if (before === after && grid === undefined) continue;

    const previous = from ? old.children(from) : [];
    const updated = to ? next.children(to) : [];
    const marks = (tree: Tree, children: Element[]) => children
      .filter((el) => structureMarks.has(el.tagName)).map(tree.raw).join("");
    if (marks(old, previous) !== marks(next, updated))
      throw new Error("Cannot replace a pending row or cell revision while tracking a formatting change.");
    if ([...previous, ...updated].some((el) => el.tagName === name + "Change"))
      throw new Error("Review the existing table formatting revision before changing the same properties.");
    const props = (tree: Tree, children: Element[]) => children
      .filter((el) => !structureMarks.has(el.tagName)).map(tree.raw).join("");
    const original = props(old, previous);
    const content = grid ?? (to ? next.inner(to) : "");
    const different = original !== (grid ?? props(next, updated));
    if (!different && grid === undefined) continue;
    const wrap = (xml: string) => `<${name}>${xml}</${name}>`;
    const change = different
      ? writer(tag + "Change", from ? inside(from, original) : wrap(""))
      : "";
    const preceding = tag === "tblGrid" ? "w:tblPr" : tag === "trPr" ? "w:tblPrEx" : undefined;
    const start = to?.start ??
      next.children(current).find((el) => el.tagName === preceding)?.end ??
      current.openEnd;
    patches.push({
      start,
      end: to?.end ?? start,
      xml: to ? inside(to, content + change) : wrap(change),
    });
  }
  return patches;
}

function trackMembers(
  old: Tree,
  next: Tree,
  tag: "tr" | "tc",
  oldKeys: string[],
  newKeys: string[],
  writer: Writer,
  kept: (before: string, after: string, i: number, j: number) => string,
  columns?: string
) {
  const children = (tree: Tree) => {
    const siblings = tree.children(tree.root);
    const members = siblings.filter((el) => el.tagName === "w:" + tag);
    if (members.length && siblings.indexOf(members.at(-1)!) - siblings.indexOf(members[0]!) + 1 !== members.length)
      throw new Error("Cannot move markup between tracked rows or cells safely.");
    return members;
  };
  const a = children(old),
    b = children(next);
  if (a.length !== oldKeys.length || b.length !== newKeys.length || !a.length || !b.length)
    throw new Error("Cannot safely map tracked table changes to source rows.");
  let i = 0,
    j = 0,
    content = "";
  for (const part of diffArrays(oldKeys, newKeys)) {
    for (let n = 0; n < part.value.length; n++) {
      if (part.added) content += markMember(next.raw(b[j++]!), tag, "ins", writer);
      else if (part.removed) content += markMember(old.raw(a[i++]!), tag, "del", writer);
      else {
        content += kept(old.raw(a[i]!), next.raw(b[j]!), i, j);
        i++;
        j++;
      }
    }
  }
  const xml = next.raw(next.root);
  let prefix = xml.slice(0, b[0]!.start);
  for (const patch of tablePropertyChanges(old, old.root, next, next.root, writer, columns).reverse()) {
    prefix = prefix.slice(0, patch.start) + patch.xml + prefix.slice(patch.end);
  }
  return prefix + content + xml.slice(b[b.length - 1]!.end);
}

function sameBlocks(left: DocNode[], right: DocNode[]): boolean {
  return left.length === right.length && left.every((node, i) => {
    const current = right[i]!;
    return node === current || (node.blockId === current.blockId && node.type === current.type &&
      (node.type !== "table" || (current.type === "table" && sameGrid(node, current))));
  });
}

function sameGrid(left: TableNode, right: TableNode): boolean {
  return left.rows.length === right.rows.length && left.rows.every((row, r) => {
    const current = right.rows[r]!;
    return row === current || (row.cells.length === current.cells.length &&
      row.cells.every((cell, c) => sameBlocks(cell.nodes, current.cells[c]!.nodes)));
  });
}

function blockKeys(nodes: DocNode[]) {
  const ids = nodes.map((node) => node.blockId);
  if (!ids.length || ids.some((id) => !id) || new Set(ids).size !== ids.length)
    throw new Error("Cannot identify each block inside this table cell safely.");
  return ids as string[];
}

function trackCellBlocks(
  before: string, after: string, writer: Writer, original: TableCellNode, current: TableCellNode
) {
  if (sameBlocks(original.nodes, current.nodes))
    return before === after ? before : reviseCellContents(before, after, writer);
  function read(xml: string, cell: TableCellNode) {
    const tree = xmlTree(xml);
    const blocks = tree.children(tree.root).filter((el) => el.tagName !== "w:tcPr");
    if (blocks.length !== cell.nodes.length || blocks.some((el, i) =>
      el.tagName !== (cell.nodes[i]!.type === "table" ? "w:tbl" : "w:p")))
      throw new Error("Cannot track changes to wrapped table cell blocks safely.");
    return { tree, blocks, ids: blockKeys(cell.nodes) };
  }
  const old = read(before, original), next = read(after, current);
  const order: MarkedBlock[] = [];
  let i = 0, j = 0;
  for (const part of diffArrays(old.ids, next.ids)) {
    for (let n = 0; n < part.value.length; n++) {
      if (part.added || part.removed) {
        const mark = part.added ? "ins" : "del";
        const source = part.added ? next : old;
        const index = part.added ? j++ : i++;
        const node = (part.added ? current : original).nodes[index]!;
        const xml = markBlock(source.tree.raw(source.blocks[index]!), mark, writer);
        order.push({ node, xml, mark, changed: true });
        continue;
      }
      const previous = original.nodes[i]!, node = current.nodes[j]!;
      const left = old.tree.raw(old.blocks[i++]!), right = next.tree.raw(next.blocks[j++]!);
      if (node.type !== previous.type)
        throw new Error("Cannot change the type of a tracked table cell block.");
      const xml = left === right ? right :
        node.type === "table" && previous.type === "table"
          ? reviseTable(left, right, writer, previous, node)
          : revisedParagraph(left, right, writer);
      order.push({ node, xml, changed: left !== right });
    }
  }
  markBlockBreaks(order, writer);
  writer.cellBlocks.set(current, order.map((item) => item.node));
  let prefix = after.slice(0, next.blocks[0]!.start);
  for (const patch of tablePropertyChanges(old.tree, old.tree.root, next.tree, next.tree.root, writer))
    prefix = prefix.slice(0, patch.start) + patch.xml + prefix.slice(patch.end);
  return prefix + order.map((item) => item.xml).join("") + after.slice(next.blocks.at(-1)!.end);
}

export function reviseTable(
  before: string,
  after: string,
  writer: Writer,
  original: TableNode,
  current: TableNode
): string {
  if (sameGrid(original, current)) return reviseCellContents(before, after, writer);
  // A cell can gain or lose its first paragraph without changing its grid position.
  const ids = (table: TableNode) => table.rows.map((row) => row.cells.map((cell) => blockKeys(cell.nodes)));
  const left = ids(original), right = ids(current);
  const keys = (rows: string[][][], other: Set<string>) => rows.map((row) => row.map((cell) =>
    cell.find((id) => other.has(id)) ?? cell[0]!));
  const a = keys(left, new Set(right.flat(2))), b = keys(right, new Set(left.flat(2)));
  const existing = new Set(a.flat()),
    remaining = new Set(b.flat());
  // A full replacement is ambiguous with a row or column replacement in the same position.
  if (a.length === b.length && a.some((row, r) =>
    row.length === b[r]!.length && row.some((id, c) => !remaining.has(id) && !existing.has(b[r]![c]!))))
    throw new Error("Keep one original block per table cell while tracking changes. Edit its text to replace it.");
  const rowKeys = (rows: string[][], other: Set<string>) =>
    rows.map((row) => row.find((id) => other.has(id)) ?? row[0]!);
  const old = xmlTree(before),
    next = xmlTree(after);
  let columns: string | undefined;
  const grid = (tree: Tree) =>
    tree.children(tree.root).find((el) => el.tagName === "w:tblGrid");
  const previous = grid(old),
    currentGrid = grid(next);
  if (previous && currentGrid) {
    const oldCols = old.children(previous).filter((c) => c.tagName === "w:gridCol");
    const newCols = next.children(currentGrid).filter((c) => c.tagName === "w:gridCol");
    const priorRow = a.find((row) => row.some((id) => remaining.has(id)));
    const nextRow = b.find((row) => row.some((id) => existing.has(id)));
    if (
      priorRow &&
      nextRow &&
      priorRow.some((id) => !remaining.has(id)) &&
      oldCols.length === priorRow.length &&
      newCols.length === nextRow.length
    ) {
      let i = 0,
        j = 0;
      columns = "";
      for (const part of diffArrays(priorRow, nextRow)) {
        for (let n = 0; n < part.value.length; n++) {
          columns += part.removed ? old.raw(oldCols[i]!) : next.raw(newCols[j++]!);
          if (!part.added) i++;
        }
      }
    }
  }
  return trackMembers(
    old,
    next,
    "tr",
    rowKeys(a, remaining),
    rowKeys(b, existing),
    writer,
    (left, right, i, j) =>
      trackMembers(xmlTree(left), xmlTree(right), "tc", a[i]!, b[j]!, writer, (l, r, c, d) =>
        trackCellBlocks(l, r, writer, original.rows[i]!.cells[c]!, current.rows[j]!.cells[d]!)
      ),
    columns
  );
}

function reviseCellContents(
  before: string,
  after: string,
  writer: Writer
): string {
  const old = xmlTree(before),
    next = xmlTree(after);
  function members(tree: Tree) {
    const found: Element[] = [];
    function visit(parent: Element) {
      if (["w:tbl", "w:tr", "w:tc"].includes(parent.tagName)) found.push(parent);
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
  const a = members(old),
    b = members(next);
  if (a.length !== b.length || b.some((el, i) => el.tagName !== a[i]!.tagName))
    throw new Error("Cannot track a structural change inside a table cell.");
  let result = "", cursor = 0;
  for (const [i, el] of b.entries()) {
    const prior = a[i]!;
    if (el.tagName === "w:p") {
      const previous = old.raw(prior), current = next.raw(el);
      if (previous === current) continue;
      result += after.slice(cursor, el.start) + revisedParagraph(previous, current, writer);
      cursor = el.end;
      continue;
    }
    for (const patch of tablePropertyChanges(old, prior, next, el, writer)) {
      if (patch.start < cursor) throw new Error("Cannot safely track overlapping table properties.");
      result += after.slice(cursor, patch.start) + patch.xml;
      cursor = patch.end;
    }
  }
  return result + after.slice(cursor);
}
