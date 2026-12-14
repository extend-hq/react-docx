import type { TableNode } from "@extend-ai/react-docx-doc-model";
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

function trackMembers(
  old: Tree,
  next: Tree,
  tag: "tr" | "tc",
  oldKeys: string[],
  newKeys: string[],
  writer: Writer,
  kept: (before: string, after: string, i: number, j: number) => string
) {
  const children = (tree: Tree) =>
    tree.children(tree.root).filter((el) => el.tagName === "w:" + tag);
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
  return xml.slice(0, b[0]!.start) + content + xml.slice(b[b.length - 1]!.end);
}

export function reviseTable(
  before: string,
  after: string,
  writer: Writer,
  original: TableNode,
  current: TableNode
): string {
  const keys = (table: TableNode) =>
    table.rows.map((row) => row.cells.map((c) => c.nodes[0]?.blockId ?? ""));
  const a = keys(original),
    b = keys(current);
  if (JSON.stringify(a) === JSON.stringify(b)) return reviseCellContents(before, after, writer);
  const existing = new Set(a.flat()),
    remaining = new Set(b.flat());
  const rowKeys = (rows: string[][], other: Set<string>) =>
    rows.map((row) => row.find((id) => other.has(id)) ?? row[0]!);
  const old = xmlTree(before),
    next = xmlTree(after);
  let result = trackMembers(
    old,
    next,
    "tr",
    rowKeys(a, remaining),
    rowKeys(b, existing),
    writer,
    (left, right, i, j) =>
      trackMembers(xmlTree(left), xmlTree(right), "tc", a[i]!, b[j]!, writer, (l, r) =>
        reviseCellContents(l, r, writer)
      )
  );
  const grid = (tree: Tree) =>
    tree.children(tree.root).find((el) => el.tagName === "w:tblGrid");
  const previous = grid(old),
    currentGrid = grid(next);
  if (previous && currentGrid) {
    const oldCols = old.children(previous).filter((c) => c.tagName === "w:gridCol");
    const newCols = next.children(currentGrid).filter((c) => c.tagName === "w:gridCol");
    const priorRow = a.find((row) => row.some((id) => remaining.has(id)));
    const nextRow = b.find((row) => row.some((id) => existing.has(id)));
    let columns = next.inner(currentGrid);
    if (
      priorRow &&
      nextRow &&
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
    const prior = "<w:tblGrid>" + old.inner(previous) + "</w:tblGrid>";
    const change = columns === old.inner(previous) ? "" : writer("tblGridChange", prior);
    const updated = inside(currentGrid, columns + change);
    result = result.slice(0, currentGrid.start) + updated + result.slice(currentGrid.end);
  }
  return result;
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
      if (parent.tagName === "w:tc") found.push(parent);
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
  function cellProperties(tree: Tree, cell: Element) {
    const props = tree.children(cell).find(el => el.tagName === "w:tcPr");
    const children = props ? tree.children(props) : [];
    const shading = children.find(el => el.tagName === "w:shd");
    return { props, children, shading: shading && tree.raw(shading) };
  }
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
    const from = cellProperties(old, prior), to = cellProperties(next, el);
    if (from.shading === to.shading || to.children.some(c => c.tagName === "w:tcPrChange")) continue;
    const previous = from.children
      .filter(c => !["w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange"].includes(c.tagName))
      .map(old.raw).join("");
    const change = writer("tcPrChange", "<w:tcPr>" + previous + "</w:tcPr>");
    const props = to.props;
    result += after.slice(cursor, props?.start ?? el.openEnd) +
      (props ? inside(props, next.inner(props) + change) : "<w:tcPr>" + change + "</w:tcPr>");
    cursor = props?.end ?? el.openEnd;
  }
  return result + after.slice(cursor);
}
