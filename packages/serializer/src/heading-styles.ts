import {
  scanBalancedXml,
  xmlAttribute,
  type DocModel,
  type DocNode,
} from "@extend-ai/react-docx-doc-model";
import { createMinimalDocxPackage, type OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import { append, withDefinitionPart } from "./definition-parts";

export function withHeadingStyles(model: DocModel, base?: OoxmlPackage) {
  const levels = new Set<number>();
  function visit(node: DocNode) {
    if (node.type === "table") {
      for (const row of node.rows) for (const cell of row.cells) cell.nodes.forEach(visit);
    } else if (node.type === "paragraph") {
      const level = node.style?.headingLevel;
      if (node.style?.generatedHeadingStyle && level && level >= 1 && level <= 9 && Number.isInteger(level) && node.style?.styleId === "Heading" + level)
        levels.add(level);
    }
  }
  model.nodes.forEach(visit);
  for (const definition of model.metadata.paragraphStyles) {
    if (/^Heading[1-9]$/.test(definition.id)) levels.delete(Number(definition.id.slice(-1)));
  }
  if (!levels.size) return base;
  const source = base ?? createMinimalDocxPackage();
  const doc = model.metadata.sourcePartNames?.document ?? "word/document.xml";
  const name = model.metadata.sourcePartNames?.styles ?? doc.slice(0, doc.lastIndexOf("/") + 1) + "styles.xml";
  const original = source.parts.get(name)?.content ??
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>';
  const scan = scanBalancedXml(original);
  if (scan.malformed || scan.elements[0]?.tagName !== "w:styles") return base;
  const existing = new Set(scan.elements.filter(el => el.tagName === "w:style")
    .map(el => xmlAttribute(el.openTag, "w:styleId")));
  let added = "";
  for (const level of levels) {
    if (existing.has("Heading" + level)) continue;
    added += `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/>` +
      `<w:qFormat/><w:pPr><w:outlineLvl w:val="${level - 1}"/></w:pPr></w:style>`;
  }
  if (!added) return base;
  return withDefinitionPart(model, source, "styles", name, append(original, "w:styles", added));
}
