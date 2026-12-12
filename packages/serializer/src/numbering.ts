import type { DocModel } from "@extend-ai/react-docx-doc-model";
import {
  createMinimalDocxPackage,
  type OoxmlPackage,
} from "@extend-ai/react-docx-ooxml-core";

const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rels = "http://schemas.openxmlformats.org/package/2006/relationships";

function append(xml: string, root: string, content: string) {
  const closing = "</" + root + ">";
  if (xml.includes(closing)) return xml.replace(closing, () => content + closing);
  const empty = new RegExp("(<" + root + "\\b[^>]*)\\s*/>");
  if (!empty.test(xml)) throw new Error("Cannot update the list definitions safely.");
  return xml.replace(empty, (_, start) => start + ">" + content + closing);
}

export function withLists(model: DocModel, base?: OoxmlPackage): OoxmlPackage | undefined {
  const generated = model.metadata.numberingDefinitions?.instances.filter(
    (n) => n.generatedList
  );
  if (!generated?.length) return base;
  const source = base ?? createMinimalDocxPackage();
  const parts = new Map(source.parts);
  const document = model.metadata.sourcePartNames?.document ?? "word/document.xml";
  const dir = document.slice(0, document.lastIndexOf("/") + 1);
  const relName = dir + "_rels/" + document.slice(dir.length) + ".rels";
  let relationships = parts.get(relName)?.content ?? `<Relationships xmlns="${rels}"/>`;
  const name = model.metadata.sourcePartNames?.numbering ?? dir + "numbering.xml";
  if (!/^[\w.\-/]+$/.test(name)) throw new Error("Cannot update the numbering part.");
  let xml =
    parts.get(name)?.content ??
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>';
  for (const { numId, abstractNumId, generatedList } of generated) {
    if (!Number.isSafeInteger(numId) || !Number.isSafeInteger(abstractNumId))
      throw new Error("Invalid numbering id.");
    if (new RegExp(`<w:num\\b[^>]*\\bw:numId=["']${numId}["']`).test(xml)) continue;
    const bullet = generatedList === "bullet";
    const levels = Array.from(
      { length: 9 },
      (_, i) =>
        `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${
          bullet ? "bullet" : "decimal"
        }"/><w:lvlText w:val="${
          bullet ? "•" : "%" + (i + 1) + "."
        }"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${
          720 * (i + 1)
        }" w:hanging="360"/></w:pPr></w:lvl>`
    ).join("");
    const definition = `<w:abstractNum w:abstractNumId="${abstractNumId}"><w:multiLevelType w:val="multilevel"/>${levels}</w:abstractNum>`;
    const first = xml.search(/<w:num\b/);
    xml =
      first === -1
        ? append(xml, "w:numbering", definition)
        : xml.slice(0, first) + definition + xml.slice(first);
    xml = append(
      xml,
      "w:numbering",
      `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abstractNumId}"/></w:num>`
    );
  }
  parts.set(name, { name, content: xml });
  if (!/\bType=["'][^"']*\/numbering["']/.test(relationships)) {
    let i = 1;
    while (relationships.includes("rId" + i + '"') || relationships.includes("rId" + i + "'"))
      i++;
    relationships = append(
      relationships,
      "Relationships",
      `<Relationship Id="rId${i}" Type="${office}/numbering" Target="/${name}"/>`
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
        `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>`
      ),
    });
  }
  return { ...source, parts };
}
