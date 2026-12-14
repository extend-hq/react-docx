import { describe, it, expect } from "vitest";
import {
  createDocxAgent,
  openDocxAgentDocument,
  applyDocxOps,
  indexDocxBlocks,
  type DocxAgent,
  type DocxAgentOptions,
} from "@extend-ai/react-docx/agent";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { extractDocumentReview } from "@extend-ai/react-docx-doc-model";
import { loadDocx, p, table, bodyTexts } from "./agent-fixtures";

async function setup(body: string, options: DocxAgentOptions = {}) {
  const { pkg } = await loadDocx(body);
  const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
  const agent = createDocxAgent(doc, options);
  const parts = async () => (await parseDocx(await doc.getDocxBytes())).parts;
  const xml = async () => (await parts()).get("word/document.xml")!.content;
  const reopen = async () =>
    (await openDocxAgentDocument(await doc.getDocxBytes())).getModel();
  return { doc, agent, parts, xml, reopen };
}
async function edit(agent: DocxAgent, ...ops: unknown[]) {
  const result = await agent.callTool("docx_edit", { ops });
  expect(result.isError, result.content[0]?.text).not.toBe(true);
  expect(result.structuredContent?.refused, result.content[0]?.text).toEqual([]);
  return result;
}

describe("rich document operations", () => {
  it.each(["apply", "propose"] as const)(
    "keeps cleared highlights out of the current text during %s and after reopening",
    async (edits) => {
      const { doc, agent, reopen, xml } = await setup(
        '<w:p><w:r><w:t>Plain</w:t></w:r><w:r><w:rPr><w:b/><w:highlight w:val="yellow"/></w:rPr><w:t>Title</w:t></w:r></w:p>' +
        '<w:p><w:r><w:rPr><w:i/><w:highlight w:val="green"/></w:rPr><w:t>Body</w:t></w:r></w:p>',
        { edits, trackChanges: true }
      );
      const highlights = (model: ReturnType<typeof doc.getModel>) =>
        model.nodes.flatMap((node) => node.type === "paragraph"
          ? node.children.map((child) => child.type === "text" && child.style?.highlight)
          : []);
      const source = doc.getModel();
      await edit(agent, ...["body/0", "body/1"].map((block) => ({
        op: "formatText", block, style: { highlight: "none" },
      })));
      const tracked = await reopen();
      expect(highlights(tracked)).toEqual([undefined, undefined, undefined]);
      expect(tracked.nodes[0]).toMatchObject({
        children: [{ text: "Plain" }, { text: "Title", style: { bold: true } }],
      });
      expect(tracked.nodes[1]).toMatchObject({
        children: [{ text: "Body", style: { italic: true } }],
      });
      const { revisions } = await extractDocumentReview(tracked);
      expect(revisions.flatMap((r) => r.properties?.before
        .filter((p) => p.name === "w:highlight").map((p) => p.attributes?.["w:val"]) ?? []
      )).toEqual(["yellow", "green"]);
      if (edits === "propose") {
        expect(doc.getModel()).toBe(source);
        expect(agent.getProposal()?.accept().ok).toBe(true);
        expect(await xml()).not.toContain("<w:highlight");
      }
      expect(highlights(doc.getModel())).toEqual([undefined, undefined, undefined]);
      expect(doc.undo()).toBe(true);
      expect(highlights(doc.getModel())).toEqual([undefined, "yellow", "green"]);
      expect(doc.redo()).toBe(true);
      expect(highlights(await reopen())).toEqual([undefined, undefined, undefined]);
    }
  );

  it("keeps adjacent and replacement colors when clearing part of a tracked run", async () => {
    const { agent, reopen } = await setup(
      '<w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>abc</w:t></w:r></w:p>',
      { trackChanges: true }
    );
    await edit(
      agent,
      { op: "formatText", block: "body/0", find: "b", style: { highlight: "none" } },
      { op: "formatText", block: "body/0", find: "c", style: { highlight: "cyan" } }
    );
    const paragraph = (await reopen()).nodes[0]!;
    expect(paragraph.type).toBe("paragraph");
    if (paragraph.type !== "paragraph") return;
    const expected = ["yellow", undefined, "cyan"];
    expect(paragraph.children.map((r) => r.type === "text" && r.style?.highlight)).toEqual(expected);
    expect(paragraph.sourceRunProvenance?.runs.map((r) => r.style?.highlight)).toEqual(expected);
  });

  it("patches a quoted range across runs, preserving other properties and one undo step", async () => {
    const { agent, doc, reopen, xml } = await setup(
      "<w:p><w:r><w:t>start ab</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>cd end</w:t></w:r></w:p>"
    );
    const source = doc.getModel();
    await edit(
      agent,
      {
        op: "formatText",
        block: "body/0",
        find: "abcd",
        style: {
          bold: true,
          color: "#006655",
          fontSizePt: 12.5,
          underline: true,
          highlight: "yellow",
          fontFamily: "Arial",
          italic: null,
        },
      },
      {
        op: "setParagraphStyle",
        block: "body/0",
        align: "center",
        layout: {
          beforePt: 6,
          afterPt: 7,
          lineSpacing: 1.5,
          leftIndentPt: 18,
          firstLinePt: -9,
          keepNext: true,
          keepLines: true,
          pageBreakBefore: true,
        },
      }
    );
    const n = (await reopen()).nodes[0]!;
    expect(n.type).toBe("paragraph");
    if (n.type !== "paragraph") return;
    expect(
      n.children.map((r) => r.type === "text" && [r.text, !!r.style?.bold, !!r.style?.italic])
    ).toEqual([
      ["start ", false, false],
      ["ab", true, false],
      ["cd", true, true],
      [" end", false, true],
    ]);
    expect(n.style).toMatchObject({
      align: "center",
      keepNext: true,
      keepLines: true,
      pageBreakBefore: true,
      spacing: { beforeTwips: 120, afterTwips: 140, lineTwips: 360 },
      indent: { leftTwips: 360, hangingTwips: 180 },
    });
    expect(await xml()).toContain('w:color w:val="006655"');
    expect(await xml()).toContain('w:sz w:val="25"');
    expect(doc.undo()).toBe(true);
    expect(doc.getModel()).toBe(source);
    expect(doc.redo()).toBe(true);
  });
  it.each(["apply", "propose"] as const)(
    "tracks %s formatting without duplicating any text",
    async (edits) => {
      const { agent, doc, xml, reopen } = await setup(p("abcd abcd"), {
        edits,
        trackChanges: { author: "Reviewer" },
      });
      await edit(agent, {
        op: "formatText",
        block: "body/0",
        find: "bc",
        occurrence: 2,
        style: { bold: true, verticalAlign: "superscript" },
      });
      const out = await xml();
      expect(out).toContain("<w:rPrChange ");
      expect(out).toContain('w:author="Reviewer"');
      expect(out).not.toMatch(/<w:(ins|del)\b/);
      expect(bodyTexts(await reopen())).toEqual(["abcd abcd"]);
      expect(
        (await extractDocumentReview(await reopen())).revisions.some(
          (r) => r.kind === "formatting"
        )
      ).toBe(true);
      if (edits === "propose") {
        expect(agent.getProposal()?.accept().ok).toBe(true);
        expect(await xml()).not.toContain("<w:rPrChange ");
        expect(doc.undo()).toBe(true);
        expect(await xml()).not.toContain("<w:b/>");
      }
    }
  );
  it.each(["apply", "propose"] as const)("round trips %s list definitions", async (edits) => {
    const { agent, reopen, parts } = await setup(p("A") + p("B") + p("C"), { edits });
    await edit(
      agent,
      ...["bullet", "decimal", "decimal"].map((list, i) => ({
        op: "setParagraphStyle",
        block: "body/" + i,
        layout: { list, level: i === 2 ? 1 : 0 },
      }))
    );
    const out = await parts();
    expect(out.get("word/numbering.xml")?.content).toContain('w:numFmt w:val="bullet"');
    expect(out.get("word/_rels/document.xml.rels")?.content).toContain("/numbering");
    const model = await reopen();
    expect(model.metadata.numberingDefinitions?.instances.length).toBe(2);
    expect(model.nodes[2]?.style).toMatchObject({ numbering: { ilvl: 1 } });
  });
  it.each(["apply", "propose"] as const)(
    "keeps %s table and cell identities through later ops",
    async (edits) => {
      const { agent, reopen, doc, xml } = await setup(p("End"), { edits });
      await edit(agent, {
        op: "insertTable",
        rows: [
          ["One", "Two"],
          ["A", "B"],
        ],
        before: "body/0",
      });
      const preview = agent.getProposal()?.preview ?? doc.getModel();
      const entries = indexDocxBlocks(preview).entries;
      const id = entries[0]!.id;
      await edit(
        agent,
        { op: "editTable", block: id, action: "insertRow", index: 2, values: ["C", "D"] },
        {
          op: "editTable",
          block: id,
          action: "insertColumn",
          index: 1,
          values: ["1", "2", "3"],
        },
        { op: "formatText", block: entries[1]!.id, style: { bold: true } },
        { op: "setParagraphStyle", block: entries[1]!.id, align: "right" }
      );
      if (edits === "propose") {
        expect(await xml()).toContain("<w:ins ");
        expect(agent.getProposal()?.accept().ok).toBe(true);
        expect(doc.getModel().nodes[0]!.blockId).toBe(id);
      }
      const t = (await reopen()).nodes[0]!;
      if (t.type !== "table") throw Error("Expected table");
      expect(t.rows.map((r) => r.cells.length)).toEqual([3, 3, 3]);
      expect(t.rows[0]!.cells[1]!.nodes[0]!.style).toMatchObject({ align: "right" });
      expect(await xml()).toMatch(/<w:b\b/);
      await edit(
        agent,
        { op: "editTable", block: id, action: "deleteColumn", index: 1 },
        { op: "editTable", block: id, action: "deleteRow", index: 2 }
      );
      if (edits === "propose") expect(agent.getProposal()?.accept().ok).toBe(true);
      expect((await xml()).match(/<w:tc>/g)?.length).toBe(4);
      expect(doc.undo()).toBe(true);
      if (edits === "propose") expect(doc.undo()).toBe(true);
      expect(bodyTexts(doc.getModel())).toEqual(["End"]);
    }
  );
  it.each(["insertRow", "deleteRow", "insertColumn", "deleteColumn"] as const)(
    "writes native %s markup",
    async (action) => {
      const { agent, doc, xml, reopen } = await setup(
        table([
          ["AA", "BB"],
          ["CC", "DD"],
        ]) + p("end"),
        { edits: "propose" }
      );
      await edit(agent, {
        op: "editTable",
        block: "body/0",
        action,
        index: 2,
        ...(action.startsWith("insert") ? { values: ["X", "Y"] } : {}),
      });
      const out = await xml();
      expect(out).toContain(
        "<w:" +
          {
            insertRow: "ins",
            deleteRow: "del",
            insertColumn: "cellIns",
            deleteColumn: "cellDel",
          }[action] +
          " "
      );
      const t = (await reopen()).nodes[0]!;
      if (t.type !== "table") throw Error("Expected table");
      expect(t.rows.length).toBe(action === "insertRow" ? 3 : action === "deleteRow" ? 1 : 2);
      const read = await createDocxAgent(
        await openDocxAgentDocument(await doc.getDocxBytes())
      ).callTool("docx_read", {});
      expect((read.structuredContent?.blocks as { columns: number }[])[0]?.columns).toBe(
        action === "insertColumn" ? 3 : action === "deleteColumn" ? 1 : 2
      );
    }
  );
  it.each(["apply", "propose"] as const)(
    "persists %s comments with a trusted author",
    async (edits) => {
      const { agent, parts, xml, reopen } = await setup(p("check this text"), {
        edits,
        trackChanges: { author: "Team" },
      });
      await edit(agent, {
        op: "addComment",
        block: "body/0",
        find: "this",
        text: "Clarify",
        author: "spoofed",
      });
      expect(await xml()).toContain("commentRangeStart");
      expect((await parts()).get("word/comments.xml")?.content).toContain('w:author="Team"');
      expect((await reopen()).metadata.comments).toHaveLength(1);
    }
  );
  it.each(["apply", "propose"] as const)(
    "preserves %s hyperlinks through DOCX export and rejects unsafe targets",
    async (edits) => {
      const { agent, parts, reopen, xml } = await setup(p("Read more"), {
        edits,
        trackChanges: true,
      });
      const link = "https://example.org/a?t=1&b=2";
      const op = {
        op: "formatText",
        block: "body/0",
        find: "more",
        style: { link, underline: true },
      };
      expect(
        (
          await agent.callTool("docx_edit", {
            ops: [{ ...op, style: { link: "javascript:void(0)" } }],
          })
        ).isError
      ).toBe(true);
      await edit(agent, op);
      expect(await xml()).toContain("<w:hyperlink");
      expect((await parts()).get("word/_rels/document.xml.rels")?.content).toContain(
        "t=1&amp;b=2"
      );
      const node = (await reopen()).nodes[0]!;
      expect(
        node.type === "paragraph" &&
          node.children.some((r) => r.type === "text" && r.link === link && r.text === "more")
      ).toBe(true);
      expect(
        (await agent.callTool("docx_read", { formatting: true })).content[0]!.text
      ).toContain("link=mixed");
    }
  );
  it.each(["apply", "propose"] as const)(
    "splits and rejoins %s paragraphs preserving their runs",
    async (edits) => {
      const { agent, doc, reopen, xml } = await setup(
        "<w:p><w:r><w:t>first</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>second</w:t></w:r></w:p>" +
          p("End"),
        { edits }
      );
      await edit(agent, { op: "splitParagraph", block: "body/0", find: "second" });
      const next = (agent.getProposal()?.preview ?? doc.getModel()).nodes[1]!.blockId;
      expect(bodyTexts(await reopen())).toEqual(["first", "second", "End"]);
      await edit(agent, { op: "joinParagraphs", block: "body/0", next, text: " " });
      if (edits === "propose") expect(agent.getProposal()?.accept().ok).toBe(true);
      expect(bodyTexts(await reopen())).toEqual(["first second", "End"]);
      expect(await xml()).toMatch(/<w:b\b/);
    }
  );
  it("keeps blocked content intact during mixed batches and rejects stale reviews", async () => {
    const { doc, agent } = await setup(
      p("Keep") +
        table([
          ["A", "B"],
          ["C", "D"],
        ]),
      { edits: "propose" }
    );
    await edit(agent, { op: "editTable", block: "body/1", action: "deleteRow", index: 2 });
    const human = createDocxAgent(doc);
    const entry = indexDocxBlocks(doc.getModel()).entries.find(
      (e) => e.parent?.rowIndex === 1
    )!;
    await edit(human, { op: "setText", block: entry.id, text: "User edit" });
    expect(agent.getProposal()!.accept({ matchReview: true }).ok).toBe(false);
    expect(bodyTexts(doc.getModel())).toEqual(["Keep", "<table>"]);
    const { model } = await loadDocx(
      '<w:p><w:bookmarkStart w:id="1" w:name="mark"/><w:r><w:rPr><w:rPrChange w:id="4" w:author="Editor"><w:rPr/></w:rPrChange></w:rPr><w:t>Fixed</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
        p("Editable")
    );
    const result = applyDocxOps(
      model,
      [
        { op: "formatText", block: "body/0", find: "ix", style: { bold: true } },
        { op: "formatText", block: "body/1", style: { italic: true } },
      ],
      { onRefusal: "skip" }
    );
    if (!result.ok) throw Error(result.error.message);
    expect(result.refused[0]?.code).toBe("protected_content");
    expect(result.model.nodes[0]).toBe(model.nodes[0]);
    expect(result.model.nodes[1]).not.toBe(model.nodes[1]);
  });
  it("validates formatting, ambiguous ranges and dangerous table changes before mutation", async () => {
    const { model } = await loadDocx(p("same same") + table([["one"]]));
    for (const op of [
      { op: "formatText", block: "body/0", find: "same", style: { bold: true } },
      { op: "formatText", block: "body/0", style: { color: "red" } },
      { op: "formatText", block: "body/0", style: { bold: "true" } },
      { op: "formatText", block: "body/0", style: { sourceXml: "x" } },
      { op: "editTable", block: "body/1", action: "deleteRow", index: 1 },
      { op: "editTable", block: "body/1", action: "insertRow", index: 1, values: ["a", "b"] },
      { op: "insertTable", rows: [["a"], ["b", "c"]] },
    ])
      expect(applyDocxOps(model, [op]).ok).toBe(false);
  });
  it("restricts schema, previews, execution and page insertion in one place", async () => {
    const { agent, doc } = await setup(p("Untouched"), {
      operations: ["formatText"],
      streaming: true,
      getPage: () => ({ totalPages: 1, ranges: [] }),
    });
    const editTool = agent.tools.find((t) => t.name === "docx_edit")!;
    expect(editTool.inputSchema.properties!.ops!.items!.properties!.op!.enum).toEqual([
      "formatText",
    ]);
    expect(
      Object.keys(editTool.inputSchema.properties!.ops!.items!.properties!).sort()
    ).toEqual(["block", "find", "occurrence", "op", "style"]);
    expect(agent.tools.map((t) => t.name)).not.toContain("docx_insert_at_page");
    const input = { ops: [{ op: "setText", block: "body/0", text: "replaced" }] };
    agent.stream?.handle({ type: "tool-start", id: "call", name: "docx_edit" });
    agent.stream?.handle({ type: "tool-input", id: "call", input });
    agent.stream?.flush();
    expect(bodyTexts(doc.getModel())).toEqual(["Untouched"]);
    expect((await agent.callTool("docx_edit", input, "call")).isError).toBe(true);
    expect(doc.getRevision()).toBe(0);
    await edit(agent, { op: "formatText", block: "body/0", style: { italic: true } });
    agent.stream?.settle();
  });
});
