import { describe, expect, it } from "vitest";
import { createDocxAgent, openDocxAgentDocument, type DocxPageResolver } from "@extend-ai/react-docx/agent";
import { parseDocx, packageToArrayBuffer } from "@extend-ai/react-docx-ooxml-core";
import { bodyTexts, loadDocx, p } from "./agent-fixtures";

async function open() {
  const { pkg } = await loadDocx(p("outside") +
    '<w:p><w:r><w:t>before </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>across the boundary</w:t></w:r></w:p>');
  return openDocxAgentDocument(await packageToArrayBuffer(pkg));
}

const getPage: DocxPageResolver = (_page, model) => ({
  totalPages: 3, ranges: [{ block: model.nodes[1]!.blockId!, start: 10, end: 20 }],
});

describe("agent page tools", () => {
  it("keeps the read budget, resumes within the page and rejects out-of-page cursors", async () => {
    const doc = await open();
    const agent = createDocxAgent(doc, { getPage, readLimit: 12 });
    let from: string | undefined;
    let seen = "";
    do {
      const result = await agent.callTool("docx_read", { page: 2, from });
      const content = result.structuredContent as { blocks: { start: number; end: number; text: string }[]; next?: string };
      const block = content.blocks[0]!;
      expect(block.start).toBe(10 + seen.length);
      expect(block.end).toBe(block.start + block.text.length);
      seen += block.text;
      expect(seen.length).toBeLessThanOrEqual(10);
      from = content.next;
    } while (from);
    expect(seen).toBe("before across the boundary".slice(10, 20));
    expect((await agent.callTool("docx_read", { page: 4 })).isError).toBe(true);
    expect((await agent.callTool("docx_read", { page: 2, from: doc.getModel().nodes[0]!.blockId })).isError).toBe(true);
    expect((await createDocxAgent(doc).callTool("docx_read", { page: 2 })).isError).toBe(true);
  });

  it("checks the layout again before inserting and honors read-only sessions", async () => {
    const doc = await open();
    let start = 10;
    const agent = createDocxAgent(doc, { getPage: (page, model) => {
      const layout = getPage(page, model);
      layout.ranges[0]!.start = start;
      return layout;
    } });
    await agent.callTool("docx_read", { page: 2 });
    start++;
    const result = await agent.callTool("docx_insert_at_page", { page: 2, edge: "top", text: "*" });
    expect(result.isError).toBe(true);
    expect(bodyTexts(doc.getModel())[1]).toBe("before across the boundary");
    expect(createDocxAgent(doc, { getPage, readOnly: true }).listTools().tools.map(t => t.name))
      .not.toContain("docx_insert_at_page");
  });

  it("moves a paragraph's page-break-before onto the first inserted paragraph", async () => {
    const { pkg } = await loadDocx(p("first") + '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>second</w:t></w:r></w:p>');
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const agent = createDocxAgent(doc, { getPage: (_page, model) => ({
      totalPages: 2, ranges: [{ block: model.nodes[1]!.blockId!, start: 0, end: 6 }],
    }) });
    await agent.callTool("docx_insert_at_page", { page: 2, edge: "top", paragraphs: [{ text: "a" }, { text: "b" }] });
    const saved = (await openDocxAgentDocument(await doc.getDocxBytes())).getModel();
    expect(bodyTexts(saved)).toEqual(["first", "a", "b", "second"]);
    expect(saved.nodes.map(n => n.type === "paragraph" && n.style?.pageBreakBefore === true)).toEqual([false, true, false, false]);
  });

  it.each(["top", "end"] as const)("preserves the explicit page break when splitting at the %s edge", async edge => {
    const { pkg } = await loadDocx('<w:p><w:r><w:t>first</w:t><w:br w:type="page"/><w:t>second</w:t></w:r></w:p>');
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const agent = createDocxAgent(doc, { getPage: (page, model) => ({
      totalPages: 2, ranges: [{ block: model.nodes[0]!.blockId!, ...(page === 1 ? { start: 0, end: 5 } : { start: 6, end: 12 }) }],
    }) });
    const result = await agent.callTool("docx_insert_at_page", { page: edge === "top" ? 2 : 1, edge, paragraphs: [{ text: "note" }] });
    expect(result.isError, result.content[0]!.text).toBeFalsy();
    const bytes = await doc.getDocxBytes();
    const xml = (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
    expect(xml.match(/<w:br\b[^>]*w:type="page"/g)).toHaveLength(1);
    expect(bodyTexts((await openDocxAgentDocument(bytes)).getModel())).toEqual(edge === "top"
      ? ["first\n", "note", "second"] : ["first", "note", "\nsecond"]);
  });

  it.each(["apply", "propose"] as const)("preserves formatting and exports native revisions in %s mode", async edits => {
    const doc = await open();
    const agent = createDocxAgent(doc, { edits, getPage, trackChanges: true });
    await agent.callTool("docx_read", { page: 2 });
    const input = { page: 2, edge: "end", paragraphs: [{ text: "inserted" }] };
    const result = await agent.callTool("docx_insert_at_page", input, "page-edit");
    expect(result.isError, result.content[0]?.text).toBeFalsy();
    expect(await agent.callTool("docx_insert_at_page", input, "page-edit")).toEqual(result);
    const xml = (await parseDocx(await doc.getDocxBytes())).parts.get("word/document.xml")!.content;
    expect(xml).toContain("<w:ins ");
    if (edits === "propose") expect(agent.getProposal()!.accept().ok).toBe(true);
    expect(bodyTexts(doc.getModel())).toEqual(["outside", "before across the bo", "inserted", "undary"]);
    const node = doc.getModel().nodes[3]!;
    expect(node.type === "paragraph" && node.children.some(c => c.type === "text" && c.style?.bold)).toBe(true);
    expect(doc.undo()).toBe(true);
    expect(bodyTexts(doc.getModel())).toEqual(["outside", "before across the boundary"]);
  });
});
