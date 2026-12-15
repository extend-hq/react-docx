import { escapeXmlText, setXmlAttribute, type ParagraphNode } from "@extend-ai/react-docx-doc-model";
import { currentParagraphXml, provenanceOf } from "@extend-ai/react-docx-editor-ops";
import { visibleRuns, xmlTree } from "./revision-xml";
import { paragraphText } from "./text";

// Patch a single literal span only when both representations agree on its
// location. Preserve surrounding markup and never write a computed result.
export function patchAnchoredText(p: ParagraphNode, start: number, end: number, replacement: string) {
  const xml = currentParagraphXml(p);
  if (!xml || start >= end || /[\t\r\n]/.test(replacement) ||
      !/<w:(drawing|pict|fldChar)\b/.test(xml) ||
      /<w:(?:sdt|ins|del|moveFrom|moveTo|fldSimple|permStart|permEnd)\b/.test(xml)) return;
  const tree = xmlTree(xml);
  const visible = visibleRuns(tree);
  if (visible.text !== paragraphText(p)) return;
  const run = visible.runs.find(r => r.start <= start && end <= r.end);
  if (!run || (run.link ?? run.el).parentStart !== tree.root.start) return;
  const field = tree.elements.find(el => el.tagName === "w:fldChar");
  if (field && (field.start < run.el.end || !run.link ||
      !tree.elements.some(el => el.tagName === "w:instrText" && /\bPAGEREF\b/i.test(tree.inner(el))))) return;
  let at = run.start;
  for (const { el, text } of run.parts) {
    if (at <= start && end <= at + text.length && el.tagName === "w:t") {
      let cursor = 0;
      const children = p.children.slice();
      for (const [i, child] of children.entries()) {
        if (child.type === "image") continue;
        if (child.type !== "text") return;
        if (cursor === at && child.text === text && !child.fieldInstruction && !child.noteReference) {
          const value = text.slice(0, start - at) + replacement + text.slice(end - at);
          if (!value) return;
          const open = /^\s|\s$/.test(value) ? setXmlAttribute(el.openTag, "xml:space", "preserve") : el.openTag;
          children[i] = { ...child, text: value };
          return {
            ...p, children,
            sourceXml: xml.slice(0, el.start) + open + escapeXmlText(value) + xml.slice(el.closeStart),
            sourceTextPatch: undefined,
            sourceRunProvenance: provenanceOf(children.filter(c => c.type === "text")),
          };
        }
        cursor += child.text.length;
      }
    }
    at += text.length;
  }
}
