import { describe, expect, it } from "vitest";
import {
  createDocxAgent,
  createDocxSession,
  indexDocxBlocks,
  openDocxAgentDocument,
  type DocxOp,
} from "@extend-ai/react-docx/agent";
import { extractDocumentReviewSync } from "@extend-ai/react-docx-doc-model";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { bodyTexts, loadDocx, p, table, W_NS } from "./agent-fixtures";

async function open() {
  const { pkg } = await loadDocx(p("Body") + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>', {
    parts: {
      "word/header1.xml": `<w:hdr xmlns:w="${W_NS}">${p("Heading")}</w:hdr>`,
      "word/footer1.xml": `<w:ftr xmlns:w="${W_NS}">${p("Footer")}</w:ftr>`,
      "word/footnotes.xml": `<w:footnotes xmlns:w="${W_NS}"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Note</w:t></w:r></w:p></w:footnote></w:footnotes>`,
    },
    relationships: [["h", "header", "header1.xml"], ["f", "footer", "footer1.xml"], ["n", "footnotes", "footnotes.xml"]],
    contentTypes: [["word/header1.xml", "header"], ["word/footer1.xml", "footer"], ["word/footnotes.xml", "footnotes"]],
    sectionProperties: '<w:sectPr><w:headerReference w:type="default" r:id="h"/><w:footerReference w:type="default" r:id="f"/></w:sectPr>',
  });
  return openDocxAgentDocument(await packageToArrayBuffer(pkg));
}

const setup: DocxOp = { op: "setPageSetup", block: "body/0", pageSetup: { columns: 2 } };
const word: DocxOp = { op: "setText", block: "body/0", text: "Changed" };

function insertChart(block: string): DocxOp {
  return {
    op: "insertDrawing", block,
    drawing: {
      kind: "chart",
      chart: { chartType: "column", categories: ["A", "B"], series: [{ name: "Total", values: [3, 5] }] },
    },
  };
}

describe("tracking across edit families", () => {
  it.each(["line", "column", "page"] as const)("records insertions and deletions of a %s break", async breakType => {
    const doc = await open();
    const session = createDocxSession(doc, { trackChanges: true });
    const pageSetup = { breakType };
    expect(session.apply([{ op: "insertBreak", block: "body/0", pageSetup }])).toMatchObject({ ok: true });
    const inserted = (await parseDocx(await doc.getDocxBytes())).parts.get("word/document.xml")!.content;
    expect(inserted).toMatch(/<w:ins\b[^>]*><w:r><w:br\b[^>]*\/><\/w:r><\/w:ins>/);
    const tag = breakType === "line" ? "<w:br/>" : `<w:br w:type="${breakType}"/>`;
    expect(inserted).toContain(tag);
    const { pkg } = await loadDocx("<w:p><w:r><w:t>Body</w:t>" + tag + "</w:r></w:p>");
    const source = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const other = createDocxSession(source, { trackChanges: true });
    expect(other.apply([{ op: "removeBreak", block: "body/0", pageSetup }])).toMatchObject({ ok: true });
    const removed = (await parseDocx(await source.getDocxBytes())).parts.get("word/document.xml")!.content;
    expect(removed).toMatch(/<w:del\b[^>]*><w:r><w:br\b[^>]*\/><\/w:r><\/w:del>/);
    expect(removed).toContain(tag);
    expect(other.apply([{ op: "insertBreak", block: "body/0", pageSetup: { breakType: "section" } }]))
      .toMatchObject({ ok: true, results: [{ untracked: true }] });
    const reopened = await openDocxAgentDocument(await source.getDocxBytes());
    expect(reopened.getModel().metadata.sections).toHaveLength(2);
    expect(extractDocumentReviewSync(reopened.getModel()).revisions).toHaveLength(1);
  });

  it("falls back only for the edit that cannot be marked", async () => {
    const marker = '<w:bookmarkStart w:id="20" w:name="target"/>';
    const grid = table([["A", "B"]]).replace("</w:tc>", "</w:tc>" + marker)
      .replace("</w:tr>", '<w:bookmarkEnd w:id="20"/></w:tr>');
    const { pkg } = await loadDocx(p("Body") + grid);
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const session = createDocxSession(doc, { trackChanges: true });
    const result = session.apply([word, {
      op: "insertParagraphs", after: "body/1/row/0/cell/0/0", paragraphs: [{ text: "Extra" }],
    }], { onRefusal: "skip" });
    expect(result).toMatchObject({ ok: true, results: [{ index: 0 }, { index: 1, untracked: true }], refused: [] });
    const xml = (await parseDocx(await doc.getDocxBytes())).parts.get("word/document.xml")!.content;
    expect(xml).toContain("Changed");
    expect(xml).toContain(marker);
    expect(xml).toContain("Extra");
    expect(extractDocumentReviewSync(doc.getModel()).revisions.map(r => r.text)).toEqual(["Body", "Changed"]);
  });

  it("keeps mixed edits atomic while skipping only invalid operations in skip mode", async () => {
    const doc = await open();
    const session = createDocxSession(doc, { trackChanges: true });
    const original = doc.getModel();
    const invalid: DocxOp = { op: "setText", block: "missing", text: "Oops" };
    expect(session.apply([word, setup, invalid])).toMatchObject({ ok: false, error: { index: 2 } });
    expect(doc.getModel()).toBe(original);
    expect(session.apply([setup, invalid, word], { onRefusal: "skip" })).toMatchObject({
      ok: true, results: [{ index: 0, untracked: true }, { index: 2 }], refused: [{ index: 1 }],
    });
    expect(bodyTexts(doc.getModel())[0]).toBe("Changed");
    expect(doc.getModel().metadata.sectionPropertiesXml).toContain('w:num="2"');
    expect(extractDocumentReviewSync(doc.getModel()).revisions.length).toBe(2);
    expect(doc.undo()).toBe(true);
    expect(doc.getModel()).toBe(original);
  });

  it("preserves an unsaved image when adjacent text must fall back to a direct edit", async () => {
    const doc = await open();
    const session = createDocxSession(doc, { trackChanges: true });
    const result = session.apply([
      { op: "insertImage", block: "body/0", image: { dataBase64: "R0lGODlhAwACAPAAAAAA/wAAACH5BAAAAAAALAAAAAADAAIAAAIChF8AOw==" } },
      { op: "replaceText", block: "body/0", find: "Body", replace: "Changed" },
    ]);
    expect(result).toMatchObject({ ok: true, results: [{ untracked: true }, { untracked: true }], refused: [] });
    const saved = await parseDocx(await doc.getDocxBytes());
    expect([...saved.binaryAssets.keys()].some(name => name.includes("/media/"))).toBe(true);
  });

  it.each([true, false])("keeps the embedded workbook through review (chart first: %s)", async first => {
    const doc = await open();
    const session = createDocxSession(doc, { trackChanges: true });
    const chart = insertChart("body/0");
    const text: DocxOp = { op: "replaceText", block: "body/0", find: "Body", replace: "Changed" };
    const result = session.apply(first ? [chart, text] : [text, chart]);
    expect(result).toMatchObject({ ok: true, refused: [] });
    for (const reject of [false, true]) {
      if (reject) expect(session.apply([{ op: "review", review: { action: "rejectAll" } }])).toMatchObject({ ok: true });
      const saved = await parseDocx(await doc.getDocxBytes());
      expect(saved.parts.get("word/document.xml")!.content).toContain("<c:chart");
      expect([...saved.binaryAssets.keys()].some(name => name.endsWith(".xlsx"))).toBe(true);
    }
  });

  it("keeps a chart editable between tracked text edits and through rejection", async () => {
    const { pkg } = await loadDocx(p("First") + p("") + p("Last"));
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const agent = createDocxAgent(doc, { trackChanges: { author: "Editor" } });
    const original = doc.getModel();
    const tableEdit = await agent.callTool("docx_edit", { ops: [
      { op: "insertTable", before: "body/1", rows: [["A", "3"], ["B", "5"]] },
    ] });
    expect(tableEdit.structuredContent?.refused).toEqual([]);
    const edit = await agent.callTool("docx_edit", { ops: [
      word,
      insertChart("body/1"),
      { op: "setText", block: "body/2", text: "End" },
    ] });
    expect(edit.isError, edit.content[0]?.text).toBeFalsy();
    expect(edit.structuredContent).toMatchObject({
      results: [{ index: 0 }, { index: 1, untracked: true }, { index: 2 }], refused: [],
    });
    expect(edit.content[0]?.text).toContain("edit 2 (insertDrawing)");
    const reopened = await openDocxAgentDocument(await doc.getDocxBytes());
    const revisions = extractDocumentReviewSync(reopened.getModel()).revisions;
    expect(revisions.filter(r => r.scope === "text").map(r => r.text)).toEqual(["First", "Changed", "A", "3", "B", "5", "Last", "End"]);
    expect(revisions.filter(r => r.scope === "table_row")).toHaveLength(2);
    expect(revisions.every(r => r.author === "Editor")).toBe(true);
    const reject = createDocxSession(reopened, { trackChanges: true });
    expect(reject.apply([{ op: "review", review: { action: "rejectAll" } }])).toMatchObject({ ok: true });
    const saved = await parseDocx(await reopened.getDocxBytes());
    expect(saved.parts.get("word/document.xml")!.content).toContain("<c:chart");
    expect([...saved.binaryAssets.keys()].some(name => name.endsWith(".xlsx"))).toBe(true);
    expect(doc.undo()).toBe(true);
    expect(doc.getModel()).toBe(original);
    expect(doc.redo()).toBe(true);
    expect(extractDocumentReviewSync(doc.getModel()).revisions).toHaveLength(revisions.length);
  });

  it("keeps the author's prior edits editable after an untracked change", async () => {
    const doc = await open();
    const session = createDocxSession(doc, { trackChanges: true });
    const final: DocxOp = { op: "setText", block: "body/0", text: "Final" };
    expect(session.apply([word, setup, final])).toMatchObject({ ok: true, refused: [] });
    expect(extractDocumentReviewSync(doc.getModel()).revisions.map(r => r.text)).toEqual(["Body", "Final"]);
    expect(doc.getModel().metadata.sectionPropertiesXml).toContain('w:num="2"');
  });

  it("previews a mixed proposal and exports it only after acceptance", async () => {
    const doc = await open();
    const agent = createDocxAgent(doc, { edits: "propose", trackChanges: true });
    const original = doc.getModel();
    const edit = await agent.callTool("docx_edit", { ops: [setup, word] });
    expect(edit.structuredContent?.refused).toEqual([]);
    const pending = agent.getProposal()!;
    expect(pending.requiresAcceptance).toBe(true);
    expect(doc.agentRevisions?.requiresAcceptance).toBe(true);
    const preview = doc.agentRevisions!.preview!(original);
    expect(preview.metadata.sectionPropertiesXml).toContain('w:num="2"');
    expect(bodyTexts(preview)[0]).toBe("Changed");
    expect(doc.agentRevisions!.project(original)).toBe(original);
    const saved = (await parseDocx(await doc.getDocxBytes())).parts.get("word/document.xml")!.content;
    expect(saved).not.toContain("Changed");
    expect(saved).not.toContain("w:cols");
    expect(pending.accept().ok).toBe(true);
    expect(doc.agentRevisions?.requiresAcceptance).toBe(false);
    const reopened = await openDocxAgentDocument(await doc.getDocxBytes());
    expect(reopened.getModel().metadata.sectionPropertiesXml).toContain('w:num="2"');
    expect(bodyTexts(reopened.getModel())[0]).toBe("Changed");
    expect(doc.undo()).toBe(true);
    expect(doc.getModel()).toBe(original);
  });

  it("continues exporting independent native proposals while a layout proposal waits", async () => {
    const doc = await open();
    const layout = createDocxAgent(doc, { edits: "propose", operations: ["setPageSetup"] });
    const text = createDocxAgent(doc, { edits: "propose", operations: ["setText"] });
    await layout.callTool("docx_edit", { ops: [setup] });
    await text.callTool("docx_edit", { ops: [word] });
    expect(layout.getProposal()?.requiresAcceptance).toBe(true);
    expect(text.getProposal()?.requiresAcceptance).toBe(false);
    const pending = doc.agentRevisions!.preview!(doc.getModel());
    expect(pending.metadata.sectionPropertiesXml).toContain('w:num="2"');
    expect(extractDocumentReviewSync(pending).revisions.map(r => r.text)).toEqual(["Body", "Changed"]);
    const exportModel = await openDocxAgentDocument(await doc.getDocxBytes());
    expect(exportModel.getModel().metadata.sectionPropertiesXml).not.toContain("w:cols");
    expect(extractDocumentReviewSync(exportModel.getModel()).revisions.map(r => r.text)).toEqual(["Body", "Changed"]);
    layout.getProposal()!.discard();
    expect(doc.agentRevisions?.requiresAcceptance).toBe(false);
    expect(doc.agentRevisions!.preview!(doc.getModel())).toBe(doc.agentRevisions!.project(doc.getModel()));
  });

  it("reviews the actual revision stream while recording surrounding text edits together", async () => {
    const doc = await open();
    const session = createDocxSession(doc, { trackChanges: true });
    const original = doc.getModel();
    const result = session.apply([
      word, { op: "review", review: { action: "rejectAll" } },
      { op: "replaceText", block: "body/0", find: "Body", replace: "Final" },
    ]);
    expect(result).toMatchObject({ ok: true, results: [{ index: 0 }, { index: 1 }, { index: 2 }] });
    expect(bodyTexts(doc.getModel())[0]).toBe("Final");
    expect(extractDocumentReviewSync(session.getReviewModel!()).revisions.map(r => r.text)).toEqual(["Body", "Final"]);
    expect(doc.undo()).toBe(true);
    expect(doc.getModel()).toBe(original);
  });

  it("keeps tracked changes in other stories when reverting a body edit", async () => {
    const doc = await open();
    const session = createDocxSession(doc, { trackChanges: true });
    const original = doc.getModel();
    const header = indexDocxBlocks(original, "header").entries[0]!.id;
    expect(session.apply([word, { op: "setText", block: header, text: "Title" }])).toMatchObject({ ok: true });
    expect(session.revert(original, [original.nodes[0]!.blockId!])).toBe(true);
    const reopened = await openDocxAgentDocument(await doc.getDocxBytes());
    expect(bodyTexts(reopened.getModel())[0]).toBe("Body");
    expect(extractDocumentReviewSync(reopened.getModel()).revisions.map(r => r.text)).toEqual(["Heading", "Title"]);
    expect(session.revert(original, [header])).toBe(true);
    expect(extractDocumentReviewSync(doc.getModel()).revisions).toEqual([]);
  });

  it.each(["apply", "propose"] as const)("tracks %s text in headers, footers and notes with distinct ids", async edits => {
    const doc = await open();
    const model = doc.getModel();
    const entries = (["header", "footer", "footnote"] as const).map(story => indexDocxBlocks(model, story).entries[0]!);
    const agent = createDocxAgent(doc, { edits, trackChanges: { author: "Editor" } });
    const edit = await agent.callTool("docx_edit", { ops: [
      word, ...entries.map((entry, i) => ({ op: "setText", block: entry.id, text: "New" + i })),
    ] });
    expect(edit.structuredContent?.refused).toEqual([]);
    const saved = await parseDocx(await doc.getDocxBytes());
    const ids = new Set<string>();
    for (const [i, part] of ["header1", "footer1", "footnotes", "document"].entries()) {
      const xml = saved.parts.get("word/" + part + ".xml")!.content;
      expect(xml).toContain("<w:delText");
      expect(xml).toContain(i === 3 ? "Changed" : "New" + i);
      expect(xml).toContain('w:author="Editor"');
      for (const match of xml.matchAll(/<w:(?:ins|del)\b[^>]*w:id="(\d+)"/g)) ids.add(match[1]!);
    }
    expect(ids.size).toBe(8);
    const reopened = await openDocxAgentDocument(await doc.getDocxBytes());
    expect(extractDocumentReviewSync(reopened.getModel()).revisions).toHaveLength(8);
    if (edits === "propose") {
      agent.getProposal()!.discard();
      expect(doc.getModel()).toBe(model);
      expect(doc.agentRevisions!.preview!(model)).toBe(model);
    } else {
      expect(doc.undo()).toBe(true);
      expect(doc.getModel()).toBe(model);
    }
  });

  it("tracks changes inside the original text box instead of replacing the drawing", async () => {
    const box = '<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape type="#_x0000_t202" style="width:210pt;height:45pt"><v:textbox><w:txbxContent>' +
      p("Old") + '</w:txbxContent></v:textbox></v:shape></w:pict>';
    const { pkg } = await loadDocx('<w:p><w:r><w:t>Outside</w:t></w:r><w:r>' + box + '</w:r></w:p>');
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const session = createDocxSession(doc, { trackChanges: true });
    const block = indexDocxBlocks(doc.getModel(), "textBox").entries[0]!.id;
    const outcome = session.apply([{ op: "setText", block, text: "New" }]);
    expect(outcome).toMatchObject({ ok: true });
    const saved = (await parseDocx(await doc.getDocxBytes())).parts.get("word/document.xml")!.content;
    expect(saved.match(/<w:pict\b/g)).toHaveLength(1);
    expect(saved).toMatch(/<w:txbxContent>.*?<w:del\b.*?>Old<\/w:delText>.*?<w:ins\b.*?>New<\/w:t>.*?<\/w:txbxContent>/s);
    const reopened = await openDocxAgentDocument(await doc.getDocxBytes());
    expect(indexDocxBlocks(reopened.getModel(), "textBox").entries[0]!.node)
      .toMatchObject({ children: [{ text: "New" }] });
  });

  it("resolves an existing header hyperlink while changing adjacent text", async () => {
    const target = "https://example.org/";
    const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const { pkg } = await loadDocx(p("Body"), {
      parts: {
        "word/header1.xml": `<w:hdr xmlns:w="${W_NS}" xmlns:r="${rel}"><w:p><w:hyperlink r:id="ref"><w:r><w:t>Visit</w:t></w:r></w:hyperlink><w:r><w:t> Today</w:t></w:r></w:p></w:hdr>`,
        "word/_rels/header1.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="ref" Type="${rel}/hyperlink" Target="${target}" TargetMode="External"/></Relationships>`,
      },
      relationships: [["ref", "header", "header1.xml"]],
      contentTypes: [["word/header1.xml", "header"]],
      sectionProperties: '<w:sectPr><w:headerReference w:type="default" r:id="ref"/></w:sectPr>',
    });
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const session = createDocxSession(doc, { trackChanges: true });
    const block = indexDocxBlocks(doc.getModel(), "header").entries[0]!.id;
    expect(session.apply([{ op: "replaceText", block, find: "Today", replace: "Tomorrow" }])).toMatchObject({ ok: true });
    const reopened = await openDocxAgentDocument(await doc.getDocxBytes());
    for (const model of [doc.getModel(), reopened.getModel()]) {
      const node = indexDocxBlocks(model, "header").entries[0]!.node;
      expect(node.type === "paragraph" && node.children[0]).toMatchObject({ text: "Visit", link: target });
      expect(extractDocumentReviewSync(model).revisions.map(r => r.text)).toEqual(["Today", "Tomorrow"]);
    }
  });
});
