import {
  createMinimalDocxPackage,
  type OoxmlPackage,
} from "@extend-ai/react-docx-ooxml-core";
import type { DocModel, DocNode } from "./types";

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
  const ids = new Set([...content.matchAll(/\bId\s*=\s*["']([^"']+)["']/g)].map((m) => m[1]));
  let additions = "",
    index = 0;
  for (const link of links) {
    if (!/^(https?:\/\/|mailto:)/i.test(link)) continue;
    const target = link
      .replaceAll("&", "&amp;")
      .replaceAll('"', "&quot;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;");
    if (content.includes('Target="' + target + '"')) continue;
    while (ids.has("rIdLink" + index)) index++;
    additions += `<Relationship Id="rIdLink${index++}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${target}" TargetMode="External"/>`;
  }
  if (!additions) return base;
  content = content.replace(/(<Relationships\b[^>]*)\/>/, "$1></Relationships>");
  if (!content.includes("</Relationships>"))
    throw new Error("Cannot safely add document relationships.");
  content = content.replace("</Relationships>", () => additions + "</Relationships>");
  return { ...pkg, parts: new Map(pkg.parts).set(name, { name, content }) };
}
