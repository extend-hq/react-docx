import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  createDocxAgent,
  openDocxAgentDocument,
  readDocx,
} from "@extend-ai/react-docx/agent";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { modelToDocumentXml } from "@extend-ai/react-docx-serializer";
import { loadDocx, p, reopen, savedBody, table } from "./agent-fixtures";

const start = '<w:bookmarkStart w:id="7" w:name="section"/>';
const end = '<w:bookmarkEnd w:id="7"/>';
const ins = '<w:ins w:id="18" w:author="B" w:date="2025-01-01T00:00:00Z">';
const deletion = '<w:del w:id="17" w:author="A"><w:r><w:delText>Previous</w:delText></w:r></w:del>';
const review =
  "<w:p>" +
  start +
  deletion +
  ins +
  '<w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t>First</w:t><w:br/><w:t>Second</w:t></w:r></w:ins>' +
  end +
  "</w:p>";
const deletedRow = '<w:trPr><w:del w:id="23" w:author="A"/></w:trPr>';
const insertedRow = '<w:trPr><w:ins w:id="24" w:author="B"/></w:trPr>';
const header = ["Name", "Amount", "Date"];
const body =
  p("Earlier text") +
  p("Title").replace("<w:r>", '<w:bookmarkStart w:id="8" w:name="chapter"/><w:r>') +
  review +
  p("Summary").replace("<w:r>", '<w:bookmarkStart w:id="9" w:name="summary"/><w:r>') +
  table([header, ["One", "Same", "Same"]]).replace("<w:tr>", "<w:tr>" + insertedRow) +
  table([
    header,
    ["Two", "Same", '<w:p><w:ins w:id="25" w:author="B"><w:r><w:t>Later</w:t></w:r></w:ins></w:p>'],
  ]).replace("<w:tr>", "<w:tr>" + deletedRow) +
  '<w:bookmarkEnd w:id="9"/><w:bookmarkEnd w:id="8"/>' +
  p("");

async function setup(content: string) {
  const { pkg } = await loadDocx(content);
  const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
  const xml = async () =>
    (await parseDocx(await doc.getDocxBytes())).parts.get("word/document.xml")!.content;
  const saved = async () => (await openDocxAgentDocument(await doc.getDocxBytes())).getModel();
  return { doc, xml, saved, pkg };
}

describe("formatting inside existing Word markup", () => {
  it.each(["apply", "propose"] as const)(
    "keeps the preceding %s revision intact without reopening",
    async (edits) => {
      const { doc, xml } = await setup(p("Ship by Friday") + review);
      const agent = createDocxAgent(doc, {
        edits,
        trackChanges: { author: "Reviewer", date: "2026-05-01T00:00:00Z" },
      });
      const revision = await agent.callTool("docx_edit", {
        ops: [{ op: "replaceText", block: "body/0", find: "Friday", replace: "Monday" }],
      });
      expect(revision.structuredContent?.refused).toEqual([]);
      const before = await xml();
      expect(before).toContain("Friday</w:delText>");
      expect(before).toContain("Monday</w:t>");
      const format = await agent.callTool("docx_edit", {
        ops: [
          { op: "formatText", block: "body/0", style: { highlight: "red" } },
          { op: "formatText", block: "body/1", style: { highlight: "red" } },
        ],
      });
      expect(format.structuredContent?.refused).toEqual([]);
      const marked = await xml();
      expect(marked).toContain("Monday</w:t>");
      expect(marked).toContain("<w:rPrChange ");
      expect(
        marked
          .replace(/<w:rPrChange\b[^>]*>[\s\S]*?<\/w:rPrChange>/g, "")
          .replaceAll('<w:highlight w:val="red"/>', "")
          .replaceAll("<w:rPr></w:rPr>", "")
      ).toBe(before);
    }
  );

  it("leaves old property revisions and anchors alone through successive changes", async () => {
    const oldRun = '<w:rPrChange w:id="44" w:author="A"><w:rPr><w:i/></w:rPr></w:rPrChange>';
    const oldParagraph =
      '<w:pPrChange w:id="45" w:author="B"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange>';
    const { doc, xml } = await setup(
      '<w:p><w:pPr><w:jc w:val="right"/>' +
        oldParagraph +
        "</w:pPr>" +
        start +
        "<w:r><w:rPr><w:b/>" +
        oldRun +
        "</w:rPr><w:t>Terms</w:t></w:r>" +
        end +
        "</w:p>"
    );
    const agent = createDocxAgent(doc, { trackChanges: true });
    const r = await agent.callTool("docx_edit", {
      ops: [
        { op: "formatText", block: "body/0", style: { underline: true, highlight: "red" } },
        { op: "setParagraphStyle", block: "body/0", align: "center", layout: { beforePt: 9 } },
      ],
    });
    expect(r.structuredContent?.refused).toEqual([]);
    const after = await xml();
    expect(after).toContain('<w:jc w:val="center"/>' + oldParagraph);
    expect(after).toContain('<w:highlight w:val="red"/><w:u w:val="single"/>' + oldRun);
    expect(after.match(/<w:[pr]PrChange\b/g)).toHaveLength(2);
    expect(after).toContain(start);
    expect(after).toContain(end);
  });

  it("keeps bookmarks attached when a range splits the preceding run and a cell has a pending text patch", async () => {
    const { model, pkg } = await loadDocx(
      "<w:p><w:r><w:t>Before</w:t></w:r>" +
        start +
        "<w:r><w:t>Target</w:t></w:r>" +
        end +
        "</w:p>" +
        table([["Initial"]]).replace("<w:tr>", "<w:tr>" + insertedRow)
    );
    const cell = readDocx(model).blocks.find((b) => b.cell)!;
    const formatted = applyDocxOps(model, [
      { op: "formatText", block: "body/0", find: "for", style: { italic: true } },
      { op: "replaceText", block: cell.id, find: "Initial", replace: "Revised" },
      { op: "formatText", block: cell.id, style: { highlight: "red" } },
      { op: "setParagraphStyle", block: cell.id, align: "right" },
    ]);
    if (!formatted.ok) throw Error(formatted.error.message);
    expect(formatted.model.nodes[0]).toMatchObject({ bookmarks: [{ childIndex: 3 }] });
    const saved = await savedBody(formatted.model, pkg);
    expect(saved).toContain(start + "<w:r><w:t>Target</w:t></w:r>" + end);
    expect(saved).toContain(insertedRow);
    expect(saved).toContain('<w:jc w:val="right"/>');
    expect(saved).toContain('<w:highlight w:val="red"/>');
    expect(saved).toContain("Revised</w:t>");
    expect(saved).not.toContain("Initial");
    const later = await reopen(formatted.model, pkg);
    expect(later.model.nodes[0]).toMatchObject({ bookmarks: [{ childIndex: 3 }] });
  });

  it.each(["direct", "propose", "track"])(
    "highlights all visible paragraphs and cells in %s mode",
    async (mode) => {
      const { doc, xml, saved, pkg } = await setup(body);
      const initial = doc.getModel();
      const before = await xml();
      const boundary = '</w:tbl><w:bookmarkEnd w:id="9"/><w:bookmarkEnd w:id="8"/><w:p>';
      expect(before).toContain(boundary);
      expect(await modelToDocumentXml(initial, pkg)).toContain(boundary);
      const targets = (model: typeof initial) =>
        readDocx(model, { formatting: true }).blocks.filter(
          (b) => b.text?.trim() && b.text !== "Earlier text"
        );
      const ops = targets(initial).map((b) => ({
        op: "formatText",
        block: b.id,
        style: { highlight: "red" },
      }));
      expect(ops).toHaveLength(12);
      const agent = createDocxAgent(doc, {
        edits: mode === "propose" ? "propose" : "apply",
        trackChanges: mode !== "direct",
      });
      const run = async () => {
        const r = await agent.callTool("docx_edit", { ops });
        expect(r.structuredContent?.refused, r.content[0]?.text).toEqual([]);
      };
      await run();
      const after = await xml();
      expect(after).toContain(deletion);
      expect(after).toContain(deletedRow);
      expect(after).toContain(insertedRow);
      expect(after).toContain(boundary);
      expect(after.match(/<w:highlight w:val="red"\/>/g)).toHaveLength(12);
      expect(after.match(/<w:rPrChange\b/g) ?? []).toHaveLength(mode === "direct" ? 0 : 12);
      expect(
        after
          .replace(/<w:rPrChange\b[^>]*>[\s\S]*?<\/w:rPrChange>/g, "")
          .replaceAll('<w:highlight w:val="red"/>', "")
          .replaceAll("<w:rPr></w:rPr>", "")
      ).toBe(before);
      const reopened = await saved();
      expect(targets(reopened).map((b) => b.text)).toEqual(targets(initial).map((b) => b.text));
      expect(targets(reopened).every((b) => b.formatting?.includes("highlight=red"))).toBe(true);
      expect(reopened.nodes[5]).toMatchObject({ type: "table", reviewRows: [{ sourceIndex: 0 }] });
      if (mode === "propose") {
        expect(doc.getModel()).toBe(initial);
        agent.getProposal()!.discard();
        expect(await xml()).toBe(before);
        await run();
        expect(agent.getProposal()!.accept({ matchReview: true }).ok).toBe(true);
        expect(await xml()).toBe(after.replace(/<w:rPrChange\b[^>]*>[\s\S]*?<\/w:rPrChange>/g, ""));
      }
      expect(doc.undo()).toBe(true);
      expect(await xml()).toBe(before);
      expect(doc.redo()).toBe(true);
      expect(await xml()).toContain('<w:highlight w:val="red"/>');
    }
  );

  it("patches selected text and paragraph properties without replacing a revision", async () => {
    const { model, pkg } = await loadDocx(
      review.replace(
        "<w:p>",
        '<w:p><w:pPr><w:spacing w:before="6" w:beforeLines="1"/><w:ind w:firstLine="120"/><w:rPr><w:b/></w:rPr></w:pPr>'
      )
    );
    const link = "https://example.org/?a=1&b=2";
    const result = applyDocxOps(model, [
      {
        op: "formatText",
        block: "body/0",
        find: "rst\nSe",
        style: {
          bold: true,
          italic: true,
          strike: true,
          underline: true,
          smallCaps: true,
          fontFamily: "A & B",
          fontSizePt: 13.5,
          characterSpacingTwips: 9,
          verticalAlign: "superscript",
          color: "#0077BB",
          highlight: "red",
          link,
        },
      },
      {
        op: "setParagraphStyle",
        block: "body/0",
        heading: 2,
        align: "justify",
        layout: {
          beforePt: 2,
          afterPt: 3,
          lineSpacing: 1.5,
          leftIndentPt: 5,
          rightIndentPt: 7,
          firstLinePt: -3,
          keepNext: true,
          keepLines: true,
          widowControl: false,
          pageBreakBefore: true,
          backgroundColor: "#FEDCBA",
          list: "decimal",
          level: 2,
        },
      },
    ]);
    if (!result.ok) throw Error(result.error.message);
    expect(result.rewritten).toEqual([]);
    const output = await savedBody(result.model, pkg);
    expect(output).toContain('w:ascii="A &amp; B"');
    expect(output).toContain(start + deletion + ins);
    expect(output).toContain("</w:ins>" + end);
    expect(output).toContain("<w:rPr><w:b/></w:rPr></w:pPr>");
    expect(output).toContain('<w:lang w:val="en-US"/>');
    expect(output).not.toMatch(/w:beforeLines|w:firstLine=/);
    const later = (await reopen(result.model, pkg)).model;
    expect(later.nodes[0]).toMatchObject({
      style: {
        align: "justify",
        keepNext: true,
        keepLines: true,
        widowControl: false,
        pageBreakBefore: true,
        numbering: { ilvl: 2 },
        backgroundColor: "#FEDCBA",
        spacing: { beforeTwips: 40, afterTwips: 60, lineTwips: 360 },
        indent: { leftTwips: 100, rightTwips: 140, hangingTwips: 60 },
      },
      children: [
        { text: "Fi" },
        {
          text: "rst",
          link,
          style: {
            bold: true,
            italic: true,
            strike: true,
            underline: true,
            smallCaps: true,
            fontSizePt: 13.5,
            fontFamily: "A & B",
            characterSpacingTwips: 9,
            verticalAlign: "superscript",
            color: "#0077BB",
            highlight: "red",
          },
        },
        { text: "\n" },
        { text: "Se", link },
        { text: "cond" },
      ],
    });
    const clear = applyDocxOps(later, [
      {
        op: "formatText",
        block: "body/0",
        style: {
          allCaps: true,
          smallCaps: false,
          underline: false,
          bold: false,
          italic: false,
          strike: false,
          link: "",
          highlight: "none",
          verticalAlign: "baseline",
        },
      },
      {
        op: "setParagraphStyle",
        block: "body/0",
        heading: null,
        align: null,
        layout: { list: "none" },
      },
    ]);
    if (!clear.ok) throw Error(clear.error.message);
    const cleared = await savedBody(clear.model, pkg);
    expect(cleared).toContain(start + deletion + ins);
    expect(cleared).toContain("</w:ins>" + end);
    expect(cleared).not.toMatch(/w:hyperlink|w:highlight|w:jc\b|w:outlineLvl/);
    expect(cleared).toContain('<w:numId w:val="0"/>');
    expect(cleared).toContain('<w:caps w:val="1"/>');
  });
});
