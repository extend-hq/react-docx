import { scanBalancedXml, xmlAttribute, type DocModel } from "@extend-ai/react-docx-doc-model";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";

const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rels = "http://schemas.openxmlformats.org/package/2006/relationships";

export function append(xml: string, root: string, content: string) {
  const closing = "</" + root + ">";
  if (xml.includes(closing)) return xml.replace(closing, () => content + closing);
  const empty = new RegExp("(<" + root + "\\b[^>]*)\\s*/>");
  if (!empty.test(xml)) throw new Error("Cannot update the definitions safely.");
  return xml.replace(empty, (_, start) => start + ">" + content + closing);
}

export function withDefinitionPart(
  model: DocModel, source: OoxmlPackage, kind: "numbering" | "styles", name: string, xml: string
): OoxmlPackage {
  if (/[<>"&]/.test(name)) throw new Error("Invalid definition part name.");
  const parts = new Map(source.parts);
  const document = model.metadata.sourcePartNames?.document ?? "word/document.xml";
  const dir = document.slice(0, document.lastIndexOf("/") + 1);
  const relName = dir + "_rels/" + document.slice(dir.length) + ".rels";
  let relationships = parts.get(relName)?.content ?? `<Relationships xmlns="${rels}"/>`;
  parts.set(name, { name, content: xml });
  const links = scanBalancedXml(relationships).elements.filter(el => el.tagName === "Relationship");
  if (!links.some(el => xmlAttribute(el.openTag, "Type")?.endsWith("/" + kind))) {
    const ids = new Set(links.map(el => xmlAttribute(el.openTag, "Id")));
    let i = 1;
    while (ids.has("rId" + i)) i++;
    relationships = append(
      relationships,
      "Relationships",
      `<Relationship Id="rId${i}" Type="${office}/${kind}" Target="/${name}"/>`
    );
    parts.set(relName, { name: relName, content: relationships });
  }
  const types = parts.get("[Content_Types].xml")!;
  if (
    !types.content.includes("/" + name + '"') &&
    !types.content.includes("/" + name + "'")
  ) {
    parts.set(types.name, {
      ...types,
      content: append(
        types.content,
        "Types",
        `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`
      ),
    });
  }
  return { ...source, parts };
}
