import {
  directChildElements,
  revisionLinkId,
  scanBalancedXml,
  withRevisionLinks,
  xmlAttribute,
  type DocModel,
  type DocNode,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import {
  createMinimalDocxPackage,
  type OoxmlPackage,
} from "@extend-ai/react-docx-ooxml-core";

const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
const word = "application/vnd.openxmlformats-officedocument.wordprocessingml";

function relationshipPart(name: string): string {
  const offset = name.lastIndexOf("/") + 1;
  return name.slice(0, offset) + "_rels/" + name.slice(offset) + ".rels";
}

function resolvePart(document: string, target: string): string {
  const segments = target.startsWith("/") ? [] : document.split("/").slice(0, -1);
  for (const piece of target.split("/")) {
    if (piece === "..") segments.pop();
    else if (piece && piece !== ".") segments.push(piece);
  }
  return segments.join("/");
}

function editRoot(content: string, rootName: string) {
  const scan = scanBalancedXml(content);
  const root = scan.elements[0];
  if (scan.malformed || root?.tagName !== rootName) {
    throw new Error("Cannot safely update header or footer relationships.");
  }
  const children = directChildElements(scan, root);
  const removed = new Set<XmlElementRange>();
  const added: string[] = [];
  return {
    children,
    removed,
    added,
    render() {
      if (root.selfClosing) {
        return content.slice(0, root.openEnd - 2) + ">" + added.join("") +
          "</" + rootName + ">" + content.slice(root.end);
      }
      let cursor = 0;
      let xml = "";
      for (const child of children) {
        if (!removed.has(child)) continue;
        xml += content.slice(cursor, child.start);
        cursor = child.end;
      }
      return xml + content.slice(cursor, root.closeStart) + added.join("") + content.slice(root.closeStart);
    },
  };
}

function withStoryLinks(model: DocModel, base: OoxmlPackage | undefined) {
  const links = model.metadata.revisionLinks;
  if (!links?.length) return base;
  const byId = new Map(links.map(url => [revisionLinkId(url), url]));
  for (const part of [...model.metadata.headerSections, ...model.metadata.footerSections]) {
    const targets = new Set<string>();
    function visit(node: DocNode) {
      if (node.sourceXml?.includes("rIdDocxLink")) {
        for (const el of scanBalancedXml(node.sourceXml).elements) {
          if (el.tagName !== "w:hyperlink") continue;
          const target = byId.get(xmlAttribute(el.openTag, "r:id") ?? "");
          if (target) targets.add(target);
        }
      }
      if (node.type === "table") {
        for (const row of node.rows) for (const cell of row.cells) cell.nodes.forEach(visit);
      }
    }
    part.nodes.forEach(visit);
    if (targets.size) base = withRevisionLinks(base, part.partName, [...targets]);
  }
  return base;
}

// The writer retains the story root but may rebuild descendants without their
// local declarations. Only inherit bindings that agree throughout the story.
export function preserveStoryNamespaces(model: DocModel, pkg: OoxmlPackage | undefined) {
  if (!pkg) return pkg;
  let parts: typeof pkg.parts | undefined;
  const stories = [...model.metadata.headerSections, ...model.metadata.footerSections];
  for (const section of model.metadata.sections ?? []) {
    stories.push(...section.headerSections, ...section.footerSections);
  }
  for (const name of new Set(stories.map(story => story.partName))) {
    const part = pkg.parts.get(name);
    if (!part?.content.includes("xmlns:")) continue;
    const scan = scanBalancedXml(part.content);
    const root = scan.elements[0];
    if (scan.malformed || !root || root.selfClosing) continue;
    const bindings = new Map<string, string | null>();
    for (const el of scan.elements) {
      if (el === root || !el.openTag.includes("xmlns:")) continue;
      for (const match of el.openTag.matchAll(/\s([^\s=/>]+)\s*=\s*("[^"]*"|'[^']*')/g)) {
        const key = match[1]!;
        if (!key.startsWith("xmlns:")) continue;
        const value = match[2]!;
        bindings.set(key, bindings.has(key) && bindings.get(key) !== value ? null : value);
      }
    }
    let extra = "";
    for (const [key, value] of bindings) {
      if (value && xmlAttribute(root.openTag, key) === undefined) extra += " " + key + "=" + value;
    }
    if (!extra) continue;
    const at = root.openEnd - 1;
    const content = part.content.slice(0, at) + extra + part.content.slice(at);
    parts ??= new Map(pkg.parts);
    parts.set(name, { ...part, content });
  }
  return parts ? { ...pkg, parts } : pkg;
}

/** The native writer handles story contents. Seed its owner relationships and part types. */
export function prepare(
  model: DocModel,
  base: OoxmlPackage | undefined
): OoxmlPackage | undefined {
  const edits = model.metadata.headerFooterEdits;
  if (!edits?.length) return withStoryLinks(model, base);
  const source = base ?? createMinimalDocxPackage();
  const parts = new Map(source.parts);
  const document = model.metadata.sourcePartNames?.document ?? "word/document.xml";
  const name = relationshipPart(document);
  const links = editRoot(
    parts.get(name)?.content ?? `<Relationships xmlns="${rels}"/>`,
    "Relationships"
  );
  const manifest = parts.get("[Content_Types].xml");
  if (!manifest) throw new Error("Missing package content types.");
  const types = editRoot(manifest.content, "Types");
  const byId = new Map(links.children.map(el => [xmlAttribute(el.openTag, "Id"), el]));
  const byPart = new Map(types.children.map(el => [xmlAttribute(el.openTag, "PartName"), el]));
  const live = new Set(
    [...model.metadata.headerSections, ...model.metadata.footerSections].map(s => s.partName)
  );
  const pending = new Map(edits.map(edit => [edit.relationshipId, edit]));
  for (const { relationshipId, type, partName, copyFrom, remove } of pending.values()) {
    const relation = byId.get(relationshipId);
    const override = byPart.get("/" + partName);
    const contentType = `${word}.${type}+xml`;
    if (relation && (
      xmlAttribute(relation.openTag, "Type") !== `${office}/${type}` ||
      xmlAttribute(relation.openTag, "TargetMode") === "External" ||
      resolvePart(document, xmlAttribute(relation.openTag, "Target") ?? "") !== partName
    )) throw new Error("A header or footer relationship id is already in use.");
    if (remove) {
      if (!relation) continue;
      links.removed.add(relation);
      if (!live.has(partName) && !links.children.some(el =>
        !links.removed.has(el) && resolvePart(document, xmlAttribute(el.openTag, "Target") ?? "") === partName
      )) {
        if (override) types.removed.add(override);
        parts.delete(partName);
        parts.delete(relationshipPart(partName));
      }
      continue;
    }
    if (!live.has(partName)) continue;
    if (!/^[\w./%-]+$/.test(partName) || !/^[\w.-]+$/.test(relationshipId) ||
        (type !== "header" && type !== "footer") ||
        resolvePart("", partName) !== partName ||
        (override && xmlAttribute(override.openTag, "ContentType") !== contentType)) {
      throw new Error("Invalid header or footer part.");
    }
    if (!relation) {
      if (parts.has(partName) || source.binaryAssets.has(partName) || parts.has(relationshipPart(partName))) {
        throw new Error("Cannot overwrite an unrelated header or footer part.");
      }
      links.added.push(`<Relationship Id="${relationshipId}" Type="${office}/${type}" Target="/${partName}"/>`);
      if (copyFrom) {
        // Detached stories retain the source namespace declarations and relative asset links.
        for (const path of [copyFrom, relationshipPart(copyFrom)]) {
          const part = source.parts.get(path);
          const destination = path === copyFrom ? partName : relationshipPart(partName);
          if (part) parts.set(destination, { ...part, name: destination });
        }
      }
    }
    if (!override) {
      types.added.push(`<Override PartName="/${partName}" ContentType="${contentType}"/>`);
    }
  }
  parts.set(name, { name, content: links.render() });
  parts.set(manifest.name, { ...manifest, content: types.render() });
  return withStoryLinks(model, { ...source, parts });
}
