import { expect, it } from "vitest";
import { applyDocxOps } from "@extend-ai/react-docx/agent";
import { loadDocx, p, reopen, W_NS } from "./agent-fixtures";

it.each([false, true])("defines generated heading levels once with existing styles %s", async existing => {
  const { model, pkg } = await loadDocx(p("Title") + p("Section"), existing ? {
    parts: {
      "word/styles.xml": `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Custom"/></w:style></w:styles>`,
    },
    relationships: [["rId1", "styles", "styles.xml"]],
    contentTypes: [["word/styles.xml", "styles"]],
  } : {});
  const result = applyDocxOps(model, [
    { op: "setParagraphStyle", block: "body/0", heading: 1 },
    { op: "setParagraphStyle", block: "body/1", heading: 2 },
  ]);
  if (!result.ok) throw Error(result.error.message);
  const first = await reopen(result.model, pkg);
  const saved = await reopen(first.model, first.pkg);
  const xml = saved.pkg.parts.get("word/styles.xml")!.content;
  expect(xml.match(/w:styleId="Heading1"/g)).toHaveLength(1);
  expect(xml.match(/w:styleId="Heading2"/g)).toHaveLength(1);
  if (existing) expect(xml).toContain('w:val="Custom"');
  expect(xml).toContain('<w:outlineLvl w:val="1"/>');
  expect(saved.pkg.parts.get("word/_rels/document.xml.rels")!.content.match(/\/styles"/g)).toHaveLength(1);
  expect(saved.pkg.parts.get("[Content_Types].xml")!.content.match(/styles\+xml/g)).toHaveLength(1);
});
