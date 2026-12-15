import {
  escapeXmlText,
  setXmlAttribute,
  xmlAttribute,
  type ParagraphNode,
  type TextRunNode,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import { currentParagraphXml, provenanceOf } from "@extend-ai/react-docx-editor-ops";
import { invalid, OpFailure } from "./op-core";
import { inside, visibleRuns, xmlTree } from "./revision-xml";
import { paragraphText } from "./text";

type BreakKind = "page" | "column" | "line";

function breakKind(el: XmlElementRange): string | undefined {
  if (el.tagName === "w:cr") return "line";
  if (el.tagName !== "w:br") return;
  const type = xmlAttribute(el.openTag, "w:type");
  return !type || type === "textWrapping" ? "line" : type;
}

function replaceChildren(
  paragraph: ParagraphNode, sourceXml: string, index: number, removed: number, additions: TextRunNode[]
): ParagraphNode {
  const children = paragraph.children.slice();
  children.splice(index, removed, ...additions);
  if (!children.length) children.push({ type: "text", text: "" });
  const { bookmarks } = paragraph;
  const delta = additions.length - removed;
  const prepend = index === 0 && removed === 0 && paragraph.children.length > 0;
  const shiftFrom = prepend ? 0 : index + 1;
  return {
    ...paragraph,
    children,
    sourceXml,
    sourceTextPatch: undefined,
    sourceRunProvenance: provenanceOf(children.filter(child => child.type === "text")),
    ...(bookmarks && delta && {
      bookmarks: bookmarks.map(mark => mark.childIndex < shiftFrom
        ? mark : { ...mark, childIndex: mark.childIndex + delta }),
    }),
  };
}

/** Match the visible character to its XML element so hard breaks remain distinct. */
export function editInlineBreak(
  paragraph: ParagraphNode,
  action: "insert" | "remove",
  kind: BreakKind,
  offset?: number
): ParagraphNode {
  const text = paragraphText(paragraph);
  const insert = action === "insert";
  if (insert) offset ??= text.length;
  if (offset !== undefined && (
    !Number.isInteger(offset) || offset < 0 || offset > text.length ||
    (offset > 0 && text.codePointAt(offset - 1)! > 0xffff)
  )) throw invalid("The break offset must be a UTF-16 character boundary in the paragraph.");

  const unsupported = () => new OpFailure("unsupported_target",
    "Cannot change this break without disturbing the paragraph's existing markup.",
    { block: paragraph.blockId });
  const xml = currentParagraphXml(paragraph);
  if (!xml) throw unsupported();
  let tree;
  try {
    tree = xmlTree(xml);
  } catch {
    throw unsupported();
  }
  if (tree.root.tagName !== "w:p" || tree.raw(tree.root) !== xml.trim()) throw unsupported();
  const br = kind === "line" ? "<w:br/>" : `<w:br w:type="${kind}"/>`;

  // Boundary insertions stay outside any existing hyperlink, annotation or revision.
  if (insert && (offset === 0 || offset === text.length)) {
    const run = "<w:r>" + br + "</w:r>";
    if (offset === 0 && text.length) {
      const first = tree.children(tree.root).find(el => el.tagName !== "w:pPr");
      if (!first) throw unsupported();
      const next = xml.slice(0, first.start) + run + xml.slice(first.start);
      return replaceChildren(paragraph, next, 0, 0, [{ type: "text", text: "\n" }]);
    }
    const next = inside(tree.root, tree.inner(tree.root) + run);
    const empty = paragraph.children.length === 1 && paragraph.children[0]?.type === "text" &&
      !paragraph.children[0].text && !paragraph.children[0].noteReference && !paragraph.children[0].fieldInstruction;
    return replaceChildren(paragraph, next, empty ? 0 : paragraph.children.length, empty ? 1 : 0,
      [{ type: "text", text: "\n" }]);
  }
  const visible = visibleRuns(tree);
  if (visible.text !== text || paragraph.children.some(child => child.type === "form-field"))
    throw unsupported();
  let target: { el: XmlElementRange; value: string; start: number; editable: boolean } | undefined;
  for (const run of visible.runs) {
    let position = run.start;
    const editable = run.el.parentStart === tree.root.start ||
      (run.link?.parentStart === tree.root.start && run.el.parentStart === run.link.start);
    for (const { el, text: value } of run.parts) {
      if (!value) continue;
      const end = position + value.length;
      const matches = insert ? position <= offset! && offset! <= end
        : breakKind(el) === kind && (offset === undefined || position === offset);
      if (matches) {
        if (!insert && target) throw invalid(`Multiple ${kind} breaks found. Specify the offset to remove.`);
        if (!target?.editable) target = { el, value, start: position, editable };
      }
      position = end;
    }
  }
  if (!target) throw invalid(`No matching ${kind} break at the specified location.`);
  if (!target.editable) throw unsupported();
  const { el, value, start } = target;
  const at = offset ?? start;
  const split = at - start;
  let replacement = "";
  if (insert) {
    if (!split) replacement = br + tree.raw(el);
    else if (split === value.length) replacement = tree.raw(el) + br;
    else {
      if (el.tagName !== "w:t") throw unsupported();
      const open = setXmlAttribute(el.openTag, "xml:space", "preserve");
      const part = (s: string) => open + escapeXmlText(s) + "</w:t>";
      replacement = part(value.slice(0, split)) + br + part(value.slice(split));
    }
  }
  const next = xml.slice(0, el.start) + replacement + xml.slice(el.end);
  const anchor = split === value.length ? at - 1 : at;
  let position = 0;
  for (const [index, child] of paragraph.children.entries()) {
    if (child.type !== "text") continue;
    if (anchor < position + child.text.length) {
      if (child.fieldInstruction || child.noteReference) throw unsupported();
      const n = at - position;
      const parts = [child.text.slice(0, n), insert ? "\n" : "", child.text.slice(n + (insert ? 0 : 1))];
      return replaceChildren(paragraph, next, index, 1,
        parts.filter(Boolean).map(text => ({ ...child, text })));
    }
    position += child.text.length;
  }
  throw unsupported();
}
