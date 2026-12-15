import {
  directChildElements,
  scanBalancedXml,
  setXmlAttribute,
  xmlAttribute,
  type DocModel,
  type DocNode,
  type DocumentNoteDefinition,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import {
  createMinimalDocxPackage,
  type OoxmlPackage,
} from "@extend-ai/react-docx-ooxml-core";
import { wasmModelToDocumentXml } from "@extend-ai/react-docx-wasm";

type Kind = "footnote" | "endnote";
const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const relationships = "http://schemas.openxmlformats.org/package/2006/relationships";

function read(xml: string, name: string) {
  const scan = scanBalancedXml(xml);
  const root = scan.elements[0];
  if (scan.malformed || root?.tagName !== name) {
    throw new Error("Cannot safely edit malformed note markup.");
  }
  return { root, children: directChildElements(scan, root) };
}

function append(xml: string, root: XmlElementRange, extra: string): string {
  if (root.selfClosing) {
    const tag = root.openTag.replace(/\s*\/>$/, ">");
    return xml.slice(0, root.start) + tag + extra + "</" + root.tagName + ">" + xml.slice(root.end);
  }
  return xml.slice(0, root.closeStart) + extra + xml.slice(root.closeStart);
}

function connect(pkg: OoxmlPackage, document: string, name: string, kind: Kind) {
  const dir = document.slice(0, document.lastIndexOf("/") + 1);
  const relName = dir + "_rels/" + document.slice(dir.length) + ".rels";
  const relXml = pkg.parts.get(relName)?.content ?? `<Relationships xmlns="${relationships}"/>`;
  const rels = read(relXml, "Relationships");
  if (!rels.children.some((rel) => xmlAttribute(rel.openTag, "Type")?.endsWith("/" + kind + "s"))) {
    const ids = new Set(rels.children.map((rel) => xmlAttribute(rel.openTag, "Id")));
    let id = 1;
    while (ids.has("rId" + id)) id++;
    const newRel = `<Relationship Id="rId${id}" Type="${office}/${kind}s" Target="/${name}"/>`;
    pkg.parts.set(relName, { name: relName, content: append(relXml, rels.root, newRel) });
  }
  const types = pkg.parts.get("[Content_Types].xml");
  if (!types) throw new Error("Missing package content types.");
  const { root, children } = read(types.content, "Types");
  if (!children.some((item) => xmlAttribute(item.openTag, "PartName") === "/" + name)) {
    const override = `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml"/>`;
    pkg.parts.set(types.name, { ...types, content: append(types.content, root, override) });
  }
}

function emptyNotes(kind: Kind) {
  const divider = (id: number, type: string) =>
    `<w:${kind} w:type="${type}" w:id="${id}"><w:p><w:r><w:${type}/></w:r></w:p></w:${kind}>`;
  return `<w:${kind}s xmlns:w="${word}" xmlns:r="${office}">` +
    divider(-1, "separator") + divider(0, "continuationSeparator") + `</w:${kind}s>`;
}

async function render(note: DocumentNoteDefinition, kind: Kind) {
  const nodes: DocNode[] = note.nodes?.length ? note.nodes : [
    { type: "paragraph", children: [{ type: "text", text: note.text }] },
  ];
  const story: DocModel = {
    nodes,
    metadata: { sourceParts: 0, warnings: [], headerSections: [], footerSections: [], paragraphStyles: [] },
  };
  const xml = await wasmModelToDocumentXml(story);
  const scan = scanBalancedXml(xml);
  const body = scan.elements.find((el) => el.tagName === "w:body");
  if (!body || scan.malformed) throw new Error("Cannot render the note contents.");
  const blocks = directChildElements(scan, body).filter((el) => el.tagName !== "w:sectPr");
  const content = blocks.map((el) => xml.slice(el.start, el.end)).join("");
  // A rewritten paragraph may have lost its native number field.
  if (scan.elements.some((el) => el.tagName === "w:" + kind + "Ref")) return content;
  const marker = `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>`;
  const first = blocks[0];
  if (first?.tagName !== "w:p") return "<w:p>" + marker + "</w:p>" + content;
  if (first.selfClosing) return append(content, { ...first, start: 0, end: first.end - first.start }, marker);
  const props = directChildElements(scan, first).find((el) => el.tagName === "w:pPr");
  const offset = (props?.end ?? first.openEnd) - first.start;
  return content.slice(0, offset) + marker + content.slice(offset);
}

async function update(xml: string, kind: Kind, notes: DocumentNoteDefinition[], deleted: Set<number>) {
  const { root, children } = read(xml, "w:" + kind + "s");
  const pending = new Map(notes.map((note) => [note.id, note]));
  let out = "";
  let cursor = 0;
  for (const el of children) {
    if (el.tagName !== "w:" + kind) continue;
    const raw = xmlAttribute(el.openTag, "w:id");
    if (raw == null || !Number.isSafeInteger(Number(raw))) continue;
    const id = Number(raw);
    const type = xmlAttribute(el.openTag, "w:type");
    if (type && type !== "normal") {
      if (pending.has(id)) throw new Error("Cannot reuse a reserved note identifier.");
      continue;
    }
    const note = pending.get(id);
    pending.delete(id);
    if (note ? !note.edited : !deleted.has(id)) continue;
    out += xml.slice(cursor, el.start);
    if (note) {
      const start = el.openTag.replace(/\s*\/>$/, ">");
      out += start + await render(note, kind) + "</" + el.tagName + ">";
    }
    cursor = el.end;
  }
  let added = "";
  for (const note of pending.values()) {
    if (!Number.isSafeInteger(note.id)) throw new Error("Invalid note identifier.");
    added += `<w:${kind} w:id="${note.id}">${await render(note, kind)}</w:${kind}>`;
  }
  return out + (added ? append(xml, root, added) : xml).slice(cursor);
}

/** Keep untouched note markup, special separators and part-local relationships intact. */
export async function withNoteParts(model: DocModel, base?: OoxmlPackage): Promise<OoxmlPackage | undefined> {
  const names = model.metadata.sourcePartNames;
  const document = names?.document ?? "word/document.xml";
  const dir = document.slice(0, document.lastIndexOf("/") + 1);
  let result: OoxmlPackage | undefined;
  for (const kind of ["footnote", "endnote"] as const) {
    const key = `${kind}s` as const;
    const notes = model.metadata[key];
    if (!notes) continue;
    const deleted = new Set(model.metadata.deletedNoteIds?.[kind]);
    const name = names?.[key] ?? dir + key + ".xml";
    const original = base?.parts.get(name)?.content;
    if (original && !deleted.size && !notes.some((note) => note.edited)) continue;
    if (!original && !notes.length) continue;
    const content = await update(original ?? emptyNotes(kind), kind, notes, deleted);
    if (content === original) continue;
    if (!/^[\w.\-/]+$/.test(name)) throw new Error("Invalid note part path.");
    const source = base ?? createMinimalDocxPackage();
    result ??= { ...source, parts: new Map(source.parts) };
    result.parts.set(name, { name, content });
    connect(result, document, name, kind);
  }
  return result ?? base;
}

/** Some readers assign note text in numeric order. Keep public ids stable until export. */
export function noteOrder(model: DocModel) {
  const names = model.metadata.sourcePartNames;
  const document = names?.document ?? "word/document.xml";
  const dir = document.slice(0, document.lastIndexOf("/") + 1);
  const parts = new Map<string, Map<string, Map<number, number>>>();
  function add(name: string, tag: string, ids: Map<number, number>) {
    if (!parts.has(name)) parts.set(name, new Map());
    parts.get(name)!.set(tag, ids);
  }
  for (const kind of ["footnote", "endnote"] as const) {
    const key = `${kind}s` as const;
    const notes = model.metadata[key];
    if (!notes?.some((note) => note.edited) || notes.length < 2) continue;
    const ids = notes.map((note) => note.id).sort((a, b) => a - b);
    if (new Set(ids).size !== ids.length) throw new Error("Duplicate note identifiers.");
    const changes = new Map<number, number>();
    notes.forEach(({ id }, i) => {
      if (ids[i] !== id) changes.set(id, ids[i]!);
    });
    if (changes.size) {
      add(document, "w:" + kind + "Reference", changes);
      add(names?.[key] ?? dir + key + ".xml", "w:" + kind, changes);
    }
  }
  return {
    active: parts.size !== 0,
    restore(xml: string, name = document) {
      const tags = parts.get(name);
      if (!tags) return xml;
      const scan = scanBalancedXml(xml);
      if (scan.malformed) throw new Error("Cannot renumber malformed note markup.");
      let output = "", cursor = 0;
      for (const el of scan.elements) {
        const changes = tags.get(el.tagName);
        if (!changes) continue;
        const next = changes.get(Number(xmlAttribute(el.openTag, "w:id")));
        if (next == null) continue;
        output += xml.slice(cursor, el.start) + setXmlAttribute(el.openTag, "w:id", String(next));
        cursor = el.openEnd;
      }
      return output + xml.slice(cursor);
    },
  };
}
