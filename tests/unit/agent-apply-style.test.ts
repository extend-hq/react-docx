import { describe, expect, it } from "vitest";
import { applyDocxOps, createDocxAgent, openDocxAgentDocument } from "@extend-ai/react-docx/agent";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { loadDocx, p, reopen, table, W_NS } from "./agent-fixtures";

const styles = {
  parts: {
    "word/styles.xml": `<w:styles xmlns:w="${W_NS}">
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
      <w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Short Quote"/><w:basedOn w:val="Normal"/>
        <w:pPr><w:jc w:val="center"/><w:spacing w:after="130"/></w:pPr><w:rPr><w:i/></w:rPr>
      </w:style>
    </w:styles>`,
  },
  relationships: [["rId1", "styles", "styles.xml"]] as [string, string, string][],
  contentTypes: [["word/styles.xml", "styles"]] as [string, string][],
};

const settings = {
  styleId: "Quote",
  tabStops: [{ positionTwips: 2480, alignment: "right", leader: "dot" }],
  borders: { bottom: { type: "double", sizeEighthPt: 8, spacePt: 2, color: "#334477" } },
};
const edit = { op: "applyParagraphStyle", block: "body/0", paragraph: settings };

describe("agent paragraph styles", () => {
  it("discovers named styles and applies a style, tabs and borders without disturbing protected markup", async () => {
    const { pkg } = await loadDocx(
      '<w:p><w:pPr><w:keepLines/><w:pBdr><w:top w:val="dashed"/></w:pBdr></w:pPr>' +
      '<w:bookmarkStart w:id="3" w:name="Hold"/><w:r><w:t>Words</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>', styles
    );
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const agent = createDocxAgent(doc, { edits: "apply" });
    const stylesRead = await agent.callTool("docx_read", { styles: true });
    expect(stylesRead.structuredContent?.styles).toContainEqual({ id: "Quote", name: "Short Quote" });
    const result = await agent.callTool("docx_edit", { ops: [edit] });
    expect(result.isError, result.content[0]?.text).not.toBe(true);
    const expected = {
      style: {
        ...settings, align: "center", styleName: "Short Quote", keepLines: true,
        borders: { ...settings.borders, top: { type: "dashed" } },
      },
      children: [{ type: "text", text: "Words", style: { italic: true } }],
    };
    expect(doc.getModel().nodes[0]).toMatchObject(expected);
    const next = await reopen(doc.getModel(), pkg);
    expect(next.model.nodes[0]).toMatchObject(expected);
    expect(next.model.nodes[0]?.sourceXml).toContain('<w:bookmarkStart w:id="3" w:name="Hold"/>');
    expect(next.model.nodes[0]?.sourceXml).toContain('<w:bookmarkEnd w:id="3"/>');
    expect(doc.undo()).toBe(true);
    expect(doc.getModel().nodes[0]?.sourceXml).not.toContain("<w:tabs>");
  });

  it("retains direct text formatting on a newly inserted paragraph", async () => {
    const { model, pkg } = await loadDocx(p("Body"), styles);
    const block = "fresh";
    const result = applyDocxOps(model, [
      { op: "insertParagraphs", paragraphs: [{ text: "Added" }], ids: [block] },
      { op: "formatText", block, style: { bold: true } },
      { ...edit, block },
    ]);
    if (!result.ok) throw new Error(result.error.message);
    const saved = await reopen(result.model, pkg);
    for (const current of [result.model, saved.model]) {
      expect(current.nodes[1]).toMatchObject({
        style: settings, children: [{ text: "Added", style: { bold: true, italic: true } }],
      });
    }
  });

  it("preserves direct formatting and pending text in a table cell", async () => {
    const { model, pkg } = await loadDocx(table([[p("Before", '<w:jc w:val="right"/>')]]), styles);
    const first = model.nodes[0]!;
    if (first.type !== "table") throw new Error("Missing table");
    const block = first.rows[0]!.cells[0]!.nodes[0]!.blockId!;
    const result = applyDocxOps(model, [
      { op: "replaceText", block, find: "Before", replace: "After" },
      { ...edit, block },
      { ...edit, block, paragraph: { tabStops: [], borders: { bottom: { type: "none" } } } },
    ]);
    if (!result.ok) throw new Error(result.error.message);
    const saved = await reopen(result.model, pkg);
    expect(saved.model.nodes[0]).toMatchObject({ rows: [{ cells: [{ nodes: [{
      style: { styleId: "Quote", align: "right" }, children: [{ text: "After" }],
    }] }] }] });
    expect(saved.model.nodes[0]?.sourceXml).not.toContain("<w:tabs>");
    expect(saved.model.nodes[0]?.sourceXml).toContain('<w:bottom w:val="none"');
  });

  it.each(["propose", "apply"] as const)("records %s edits as native paragraph formatting", async edits => {
    const { pkg } = await loadDocx(p("Words"), styles);
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const agent = createDocxAgent(doc, { edits, trackChanges: true });
    const result = await agent.callTool("docx_edit", { ops: [edit] });
    expect(result.isError, result.content[0]?.text).not.toBe(true);
    const saved = await parseDocx(await doc.getDocxBytes());
    const xml = saved.parts.get("word/document.xml")!.content;
    expect(xml).toContain("<w:pPrChange ");
    expect(xml).toContain('<w:pStyle w:val="Quote"/>');
    expect(xml).not.toContain("<w:delText");
  });

  it("refuses unsupported style names, malformed tab stops and invalid borders atomically", async () => {
    const { model } = await loadDocx(p("Words"), styles);
    for (const paragraph of [
      { styleId: "Missing" }, { tabStops: [{ positionTwips: 5 }, { positionTwips: 5 }] },
      { borders: { top: { type: "single", color: '"bad' } } }, { borders: { x: {} } },
      { tabStops: [{ positionTwips: 12, alignment: '"bad' }] }, { x: "unsupported" }, {},
    ]) {
      expect(applyDocxOps(model, [edit, { ...edit, paragraph }])).toMatchObject({ ok: false, error: { index: 1 } });
    }
    expect(model.nodes[0]?.sourceXml).not.toContain("<w:pBdr>");
  });
});
