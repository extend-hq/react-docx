import {
  createMinimalDocxPackage,
  type OoxmlPackage,
} from "@extend-ai/react-docx-ooxml-core";
import type { DocModel, DocNode } from "./types";
import { scanBalancedXml, xmlAttribute } from "./xml";

export function revisionLinks(model: DocModel) {
  const links = new Set(model.metadata.revisionLinks);
  function visit(node: DocNode) {
    if (node.sourceXml) return;
    if (node.type === "table") {
      for (const row of node.rows) for (const cell of row.cells) cell.nodes.forEach(visit);
    } else
      for (const run of node.children) {
        if (run.type === "text" && run.link && /^(https?:\/\/|mailto:)/i.test(run.link))
          links.add(run.link);
      }
  }
  model.nodes.forEach(visit);
  return [...links];
}

/** Source markup and its relationship must agree even when edits are reordered. */
export function revisionLinkId(target: string): string {
  let hash = 2166136261;
  for (let i = 0; i < target.length; i++)
    hash = Math.imul(hash ^ target.charCodeAt(i), 16777619);
  return "rIdDocxLink" + (hash >>> 0).toString(36);
}

/** Resolve newly introduced link targets before freezing revision markup. */
export function withRevisionLinks(
  base: OoxmlPackage | undefined,
  document: string | undefined,
  links?: readonly string[]
) {
  if (!links?.length) return base;
  const pkg = base ?? createMinimalDocxPackage();
  const path = document ?? "word/document.xml";
  const start = path.lastIndexOf("/") + 1;
  const name = path.slice(0, start) + "_rels/" + path.slice(start) + ".rels";
  let content =
    pkg.parts.get(name)?.content ??
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>';
  const ids = new Map<string, string>();
  for (const el of scanBalancedXml(content).elements) {
    const id = xmlAttribute(el.openTag, "Id");
    if (id) ids.set(id, el.openTag);
  }
  let additions = "";
  for (const link of links) {
    if (!/^(https?:\/\/|mailto:)/i.test(link)) continue;
    const target = link
      .replaceAll("&", "&amp;")
      .replaceAll('"', "&quot;")
      .replaceAll("'", "&apos;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;");
    const id = revisionLinkId(link);
    const current = ids.get(id);
    if (current) {
      if (xmlAttribute(current, "Target") === link &&
          xmlAttribute(current, "TargetMode") === "External" &&
          xmlAttribute(current, "Type")?.endsWith("/hyperlink")) continue;
      throw new Error("Cannot reuse an existing relationship for a different target.");
    }
    const relation = `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${target}" TargetMode="External"/>`;
    ids.set(id, relation);
    additions += relation;
  }
  if (!additions) return base;
  content = content.replace(/(<Relationships\b[^>]*)\/>/, "$1></Relationships>");
  if (!content.includes("</Relationships>"))
    throw new Error("Cannot safely add document relationships.");
  content = content.replace("</Relationships>", () => additions + "</Relationships>");
  return { ...pkg, parts: new Map(pkg.parts).set(name, { name, content }) };
}
