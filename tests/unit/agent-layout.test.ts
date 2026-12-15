import { describe, expect, it } from "vitest";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { applyDocxOps, callAgentTool, createDocxSession, createDocxTools, createDocxMemoryStore, indexDocxBlocks } from "@extend-ai/react-docx-agent";
import { describeLayout, parse, type Op } from "../../packages/agent/src/layout-ops";
import { LANDSCAPE, loadDocx, p, PORTRAIT, reopen, savedBody, W_NS } from "./agent-fixtures";

function edit(model: DocModel, op: Op) {
  const step = applyDocxOps(model, [op]);
  if (!step.ok) throw new Error(step.error.message);
  return { model: step.model, result: step.results[0]!, bodyEdit: step.bodyEdits[0] };
}

describe("section and page layout", () => {
  it("exposes section settings and explicit break positions through the agent tools", async () => {
    const { model, pkg } = await loadDocx(p("AB") + p("C"));
    const session = createDocxSession(createDocxMemoryStore(model));
    const { tools } = createDocxTools(session);
    const { tag } = indexDocxBlocks(model);
    const block = tag + "/0";
    const edited = await callAgentTool(tools, "docx_edit", { ops: [
      { op: "insertBreak", block, pageSetup: { breakType: "page", offset: 1 } },
      { op: "insertBreak", block, pageSetup: { breakType: "section", sectionStart: "evenPage", pageNumberStart: 6 } },
      { op: "setPageSetup", block: tag + "/1", pageSetup: { orientation: "landscape", marginBottomPt: 28 } },
    ] });
    expect(edited.isError).toBeFalsy();
    const page = await callAgentTool(tools, "docx_read", { pageSetup: true, limit: 2 });
    expect(page.structuredContent).toMatchObject({
      pageSetup: [
        { block, lastBlock: block, pageSetup: { orientation: "portrait" } },
        { block, pageSetup: { breakType: "page", offset: 1 } },
      ], next: "layout:2",
    });
    const tail = await callAgentTool(tools, "docx_read", { pageSetup: true, from: "layout:2" });
    expect(tail.structuredContent).toMatchObject({
      pageSetup: [{ block: tag + "/1", pageSetup: { sectionStart: "evenPage", pageNumberStart: 6,
        orientation: "landscape", marginBottomPt: 28 } }],
    });
    const stale = await callAgentTool(tools, "docx_read", { pageSetup: true, from: "layout:1234" });
    expect(stale.isError).toBe(true);
    const saved = await reopen(session.getModel(), pkg);
    expect(saved.model.metadata.sections).toHaveLength(2);
    expect(saved.model.nodes[0].sourceXml).toContain('<w:br w:type="page"/>');
    expect(saved.model.metadata.sectionPropertiesXml).toContain('w:bottom="560"');
  });

  it("updates only the selected section and preserves unrelated and historical properties", async () => {
    const history = '<w:sectPrChange w:id="8" w:author="Editor">' + PORTRAIT + '</w:sectPrChange>';
    const section = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="600" w:right="900"/>' +
      '<w:titlePg/><w:docGrid w:linePitch="200"/>' + history + '</w:sectPr>';
    const {model, pkg} = await loadDocx(p("A") + p("B", section) + p("C"));
    const snapshot = JSON.stringify(model);
    const {model: changed, result} = edit(model, { op: "setPageSetup", block: "body/0", pageSetup: {
      orientation: "landscape", marginTopPt: 36, marginBottomPt: 28.5, headerDistancePt: 24,
      columns: 3, columnGapPt: 12, columnSeparator: true, verticalAlignment: "center",
      pageNumberStart: 7, pageNumberFormat: "upperRoman",
    } });
    expect(JSON.stringify(model)).toEqual(snapshot);
    expect(result.changed).toContain(model.nodes[1].blockId);
    const next = await reopen(changed, pkg);
    const [first, last] = next.model.metadata.sections!;
    expect(last.sectionPropertiesXml).toBe(PORTRAIT);
    const props = first.sectionPropertiesXml!;
    expect(props).toContain('<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>');
    expect(props).toContain('w:left="600" w:right="900"');
    expect(props).toContain('w:top="720"');
    expect(props).toContain('w:bottom="570"');
    expect(props).toContain('w:header="480"');
    expect(props).toContain('<w:cols w:num="3" w:space="240" w:equalWidth="1" w:sep="1"/>');
    expect(props).toContain('<w:pgNumType w:fmt="upperRoman" w:start="7"/>');
    expect(props).toContain('<w:vAlign w:val="center"/><w:titlePg/><w:docGrid w:linePitch="200"/>' + history);
  });

  it("applies settings across sections, preserving orientation and replacing custom columns", async () => {
    const before = LANDSCAPE.replace('</w:sectPr>', '<w:cols w:equalWidth="0"><w:col w:w="2000"/><w:col w:w="3000"/></w:cols></w:sectPr>');
    const {model, pkg} = await loadDocx(p("A", before) + p("B"));
    const {model: changed, result} = edit(model, { op: "setPageSetup", block: "body/1", pageSetup: {
      allSections: true, paperSize: "a4", columns: 1, marginLeftPt: 0,
    } });
    expect(result.changed).toEqual(expect.arrayContaining(model.nodes.map(n => n.blockId)));
    const next = await reopen(changed, pkg);
    expect(next.model.metadata.sectionPropertiesXml).toContain('w:w="11906" w:h="16838"');
    const first = next.model.metadata.sections![0].sectionPropertiesXml;
    expect(first).toContain('w:w="16838" w:h="11906"');
    expect(first).toContain('w:left="0"');
    expect(first).not.toContain('<w:col ');
  });

  it("writes unequal columns, derives spacing, and restores a single column", async () => {
    const { model, pkg } = await loadDocx(p("A"));
    const { model: custom } = edit(model, { op: "setPageSetup", block: "body/0", pageSetup: {
      columnWidthsPt: [120, 312], columnSeparator: true,
    } });
    const opened = await reopen(custom, pkg);
    expect(opened.model.metadata.sectionPropertiesXml).toContain(
      '<w:cols w:num="2" w:equalWidth="0" w:sep="1"><w:col w:w="2400" w:space="720"/><w:col w:w="6240"/></w:cols>'
    );
    expect(describeLayout(opened.model.metadata.sections![0]!)).toMatchObject({
      columnWidthsPt: [120, 312], columnGapPt: 36, columnSeparator: true,
    });
    const reset = edit(opened.model, { op: "setPageSetup", block: "body/0", pageSetup: { columns: 1 } });
    expect(await savedBody(reset.model, opened.pkg)).not.toContain("<w:col ");
    expect(() => edit(model, { op: "setPageSetup", block: "body/0",
      pageSetup: { columnWidthsPt: [500, 10] } })).toThrow();
  });

  it("inserts and removes a continuous section, retaining inherited headers and paragraph markup", async () => {
    const ref = '<w:headerReference w:type="default" r:id="r1"/>';
    const section = '<w:sectPr>' + ref + '<w:pgNumType w:start="1"/></w:sectPr>';
    const {model, pkg} = await loadDocx('<w:p><w:pPr/><w:bookmarkStart w:id="1" w:name="mark"/>' +
      '<w:r><w:t>A</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' + p("B", section) + p("C"), {
      parts: { "word/header1.xml": '<w:hdr xmlns:w="' + W_NS + '">' + p("Header") + '</w:hdr>' },
      relationships: [["r1", "header", "header1.xml"]], contentTypes: [["word/header1.xml", "header"]],
    });
    const split = edit(model, { op: "insertBreak", block: "body/0", pageSetup: {
      breakType: "section", sectionStart: "continuous", columns: 2,
    } });
    const opened = await reopen(split.model, pkg);
    const sections = opened.model.metadata.sections!;
    expect(sections.map(s => s.startNodeIndex)).toEqual([0,1,2]);
    expect(sections[0].sectionPropertiesXml).toContain(ref);
    expect(sections[1].sectionPropertiesXml).not.toContain('w:headerReference');
    expect(sections[1].sectionPropertiesXml).not.toContain('w:start');
    expect(sections[1].sectionPropertiesXml).toContain('<w:type w:val="continuous"/>');
    expect(sections[1].sectionPropertiesXml).toContain('w:num="2"');
    const merged = edit(opened.model, { op: "removeBreak", block: "body/0", pageSetup: {breakType: "section"} });
    const done = await reopen(merged.model, opened.pkg);
    expect(done.model.metadata.sections!.map(s => s.startNodeIndex)).toEqual([0,2]);
    expect(done.model.metadata.sections![0].sectionPropertiesXml).toContain(ref);
    expect(done.model.metadata.sections![0].sectionPropertiesXml).toContain('w:num="2"');
    expect(done.model.metadata.headerSections).toHaveLength(1);
    expect(done.model.nodes[0].sourceXml).toContain('w:name="mark"');
    expect(done.model.nodes[0].sourceXml).not.toContain('w:sectPr');
  });

  it("adds a usable new section after the last paragraph and replays its assigned id", async () => {
    const {model, pkg} = await loadDocx(p("A"));
    const op: Op = { op: "insertBreak", block: "body/0", pageSetup: {
      breakType: "section", sectionStart: "oddPage", widthPt: 900, heightPt: 500,
    } };
    const split = edit(model, op);
    expect(split.result.created).toHaveLength(1);
    expect(split.bodyEdit).toEqual({ index: 1, inserted: 1, removed: 0 });
    const replay = edit(model, { ...op, ids: split.result.created });
    expect(replay.model).toEqual(split.model);
    const opened = await reopen(split.model, pkg);
    expect(opened.model.nodes).toHaveLength(2);
    expect(opened.model.metadata.sectionPropertiesXml).toContain('<w:type w:val="oddPage"/>');
    expect(opened.model.metadata.sectionPropertiesXml).toContain('w:w="18000" w:h="10000" w:orient="landscape"');
  });

  it("inserts and removes explicit inline breaks at text offsets", async () => {
    const {model,pkg} = await loadDocx(p("AB"));
    for (const breakType of ["page", "line", "column"] as const) {
      const pageSetup = {breakType, offset: 1};
      const add = edit(model, { op: "insertBreak", block: "body/0", pageSetup });
      const xml = await savedBody(add.model, pkg);
      expect(xml).toContain(breakType === "line" ? '<w:br/>' : '<w:br w:type="' + breakType + '"/>');
      const remove = edit(add.model, { op: "removeBreak", block: "body/0", pageSetup });
      expect(await savedBody(remove.model, pkg)).not.toContain('<w:br');
    }
  });

  it("refuses impossible dimensions, invalid combinations and duplicate or absent breaks", async () => {
    const {model} = await loadDocx(p("A", PORTRAIT) + p("B"));
    for (const pageSetup of [{columns: -1}, {columns: 1.5}, {widthPt: 200, marginLeftPt: 300},
      {pageNumberStart: 1, continuePageNumbering: true}, {paperSize: "a5" as const, widthPt: 500}]) {
      expect(() => edit(model, { op: "setPageSetup", block: "body/1", pageSetup })).toThrow();
    }
    expect(() => edit(model, { op: "insertBreak", block: "body/0", pageSetup: {breakType: "section"} })).toThrow();
    expect(() => edit(model, { op: "removeBreak", block: "body/1", pageSetup: {breakType: "section"} })).toThrow();
    expect(() => parse({ op: "removeBreak", block: "body/1", pageSetup: {breakType: "page", columns: 2} })).toThrow();
    expect(() => parse({ op: "setPageSetup", block: "body/1", pageSetup: {unexpected: true} })).toThrow();
  });
});
