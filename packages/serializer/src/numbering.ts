import type { DocModel } from "@extend-ai/react-docx-doc-model";
import {
  createMinimalDocxPackage,
  type OoxmlPackage,
} from "@extend-ai/react-docx-ooxml-core";
import { append, withDefinitionPart } from "./definition-parts";

export function withLists(model: DocModel, base?: OoxmlPackage): OoxmlPackage | undefined {
  const generated = model.metadata.numberingDefinitions?.instances.filter(
    (n) => n.generatedList
  );
  if (!generated?.length) return base;
  const source = base ?? createMinimalDocxPackage();
  const document = model.metadata.sourcePartNames?.document ?? "word/document.xml";
  const dir = document.slice(0, document.lastIndexOf("/") + 1);
  const name = model.metadata.sourcePartNames?.numbering ?? dir + "numbering.xml";
  if (!/^[\w.\-/]+$/.test(name)) throw new Error("Cannot update the numbering part.");
  let xml =
    source.parts.get(name)?.content ??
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
  return withDefinitionPart(model, source, "numbering", name, xml);
}
