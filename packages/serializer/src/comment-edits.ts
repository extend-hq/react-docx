import {
  elementsNamed,
  escapeXmlText,
  scanBalancedXml,
  setXmlAttribute,
  xmlAttribute,
  type DocModel,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";

export function hasCommentEdits(model: DocModel): boolean {
  const edits = model.metadata.commentEdits;
  return !!(
    edits?.editedIds.length ||
    edits?.deletedIds.length ||
    model.metadata.comments?.some((c) => c.isNew && /[\r\n\t]/.test(c.text))
  );
}

function scan(xml: string) {
  const parsed = scanBalancedXml(xml);
  if (parsed.malformed || !parsed.elements.length)
    throw new Error("Cannot safely update malformed comment markup.");
  return parsed;
}

function commentId(element: XmlElementRange) {
  const id = xmlAttribute(element.openTag, "w:id");
  return id && /^-?\d+$/.test(id) ? Number(id) : undefined;
}

function paragraphIds(xml: string) {
  return elementsNamed(scan(xml), "w:p").flatMap((p) => {
    const id = xmlAttribute(p.openTag, "w14:paraId");
    return id ? [id.toUpperCase()] : [];
  });
}

function replaceText(xml: string, text: string, retarget: Map<string, string>) {
  const parsed = scan(xml);
  const root = parsed.elements[0]!;
  const paragraphs = elementsNamed(parsed, "w:p");
  const last = paragraphs.at(-1);
  const lastId = last && xmlAttribute(last.openTag, "w14:paraId");
  // A reply can target an earlier paragraph of the comment being replaced.
  if (lastId && /^[0-9a-f]{8}$/i.test(lastId)) {
    for (const p of paragraphs.slice(0, -1)) {
      const id = xmlAttribute(p.openTag, "w14:paraId");
      if (id) retarget.set(id.toUpperCase(), lastId);
    }
  }
  const slice = (e: XmlElementRange) => xml.slice(e.start, e.end);
  const properties = elementsNamed(parsed, "w:pPr")[0];
  const references: string[] = [];
  const styles = new Map(elementsNamed(parsed, "w:rPr").map((p) => [p.parentStart, p]));
  for (const reference of elementsNamed(parsed, "w:annotationRef")) {
    const props = styles.get(reference.parentStart);
    references.push(`<w:r>${props ? slice(props) : ""}<w:annotationRef/></w:r>`);
  }
  const style = styles.get(elementsNamed(parsed, "w:t")[0]?.parentStart);
  const content = text
    .split(/(\r\n|[\n\t\r])/)
    .map((part) => {
      if (part === "\t") return "<w:tab/>";
      if (part.startsWith("\r") || part === "\n") return "<w:br/>";
      return part ? `<w:t xml:space="preserve">${escapeXmlText(part)}</w:t>` : "";
    })
    .join("");
  const opening = (e: XmlElementRange) => e.openTag.replace(/\/>$/, ">");
  // The final paragraph identifies the thread, while the first text run supplies formatting.
  return (
    opening(root) +
    (last ? opening(last) : "<w:p>") +
    (properties ? slice(properties) : "") +
    references.join("") +
    `<w:r>${style ? slice(style) : ""}${content}</w:r></w:p></w:comment>`
  );
}

/** Native export merges original comment definitions by id, including definitions no longer present. */
export function withCommentEdits(
  model: DocModel,
  pkg: OoxmlPackage,
  base?: OoxmlPackage
): OoxmlPackage {
  if (!hasCommentEdits(model)) return pkg;
  const edits = model.metadata.commentEdits;
  const deleted = new Set(edits?.deletedIds);
  const edited = new Set(edits?.editedIds);
  const comments = new Map(model.metadata.comments?.map((c) => [c.id, c]));
  for (const c of comments.values()) {
    if (c.isNew && /[\r\n\t]/.test(c.text)) edited.add(c.id);
  }
  const name = model.metadata.sourcePartNames?.comments ?? "word/comments.xml";
  const parts = new Map(pkg.parts);
  const removed = new Set<string>();
  const retarget = new Map<string, string>();
  const update = (
    name: string,
    tag: string,
    change: (entry: XmlElementRange, xml: string) => string | undefined
  ) => {
    const part = parts.get(name);
    if (!part) return;
    const xml = part.content;
    let content = "";
    let cursor = 0;
    for (const entry of elementsNamed(scan(xml), tag)) {
      const replacement = change(entry, xml);
      if (replacement === undefined) continue;
      content += xml.slice(cursor, entry.start) + replacement;
      cursor = entry.end;
    }
    if (cursor) parts.set(name, { ...part, content: content + xml.slice(cursor) });
  };

  // When a new comment reuses a deleted numeric id, the merged part only has its new paragraph id.
  const original = base?.parts.get(name)?.content;
  if (original && [...deleted].some((id) => comments.has(id))) {
    for (const entry of elementsNamed(scan(original), "w:comment")) {
      const id = commentId(entry);
      if (id !== undefined && deleted.has(id))
        for (const pid of paragraphIds(original.slice(entry.start, entry.end))) removed.add(pid);
    }
  }
  update(name, "w:comment", (entry, xml) => {
    const id = commentId(entry);
    if (id === undefined) return;
    const comment = comments.get(id);
    if (!comment && deleted.has(id)) {
      for (const pid of paragraphIds(xml.slice(entry.start, entry.end))) removed.add(pid);
      return "";
    }
    if (!comment || !edited.delete(id)) return;
    return replaceText(xml.slice(entry.start, entry.end), comment.text, retarget);
  });
  if (edited.size)
    throw new Error("An edited comment could not be located in the exported document.");

  if (removed.size || retarget.size) {
    const live = new Map(
      [...comments.values()].map((c) => [c.extendedParagraphId?.toUpperCase(), c])
    );
    update("word/commentsExtended.xml", "w15:commentEx", (entry, xml) => {
      const id = xmlAttribute(entry.openTag, "w15:paraId")?.toUpperCase();
      let open = entry.openTag;
      if (id && removed.has(id)) {
        const comment = live.get(id);
        if (!comment) return "";
        if (comment.isNew && comment.parentId == null)
          open = setXmlAttribute(open, "w15:paraIdParent", undefined);
      }
      const parent = xmlAttribute(open, "w15:paraIdParent");
      const target = parent && retarget.get(parent.toUpperCase());
      if (target) open = setXmlAttribute(open, "w15:paraIdParent", target);
      if (open !== entry.openTag) return open + xml.slice(entry.openEnd, entry.end);
    });
  }
  if (removed.size) {
    const durable = new Set<string>();
    update("word/commentsIds.xml", "w16cid:commentId", (entry) => {
      const id = xmlAttribute(entry.openTag, "w16cid:paraId")?.toUpperCase();
      if (!id || !removed.has(id)) return;
      const key = xmlAttribute(entry.openTag, "w16cid:durableId");
      if (key) durable.add(key.toUpperCase());
      return "";
    });
    if (durable.size) {
      update("word/commentsExtensible.xml", "w16cex:commentExtensible", (entry) => {
        const id = xmlAttribute(entry.openTag, "w16cex:durableId")?.toUpperCase();
        if (id && durable.has(id)) return "";
      });
    }
  }
  return { ...pkg, parts };
}
