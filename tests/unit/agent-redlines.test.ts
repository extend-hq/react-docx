import { describe, it, expect } from "vitest";
import {
  createDocxAgent,
  openDocxAgentDocument,
} from "@extend-ai/react-docx/agent";
import {
  parseDocx,
  packageToArrayBuffer,
} from "@extend-ai/react-docx-ooxml-core";
import { extractDocumentReview } from "@extend-ai/react-docx-doc-model";
import { bodyTexts, idAt, loadDocx, p, table } from "./agent-fixtures";

async function open(body: string) {
  const { pkg } = await loadDocx(body);
  return openDocxAgentDocument(await packageToArrayBuffer(pkg));
}
async function documentXml(bytes: ArrayBuffer) {
  return (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
}

describe("native agent revisions", () => {
  it.each(["apply", "propose"] as const)(
    "keeps a paragraph rewrite together through a second %s turn",
    async (edits) => {
      const original = "Click the text to edit it, or use Open to load a document.";
      const replacement = "To extend is to reach beyond a boundary and make something larger, more capable, or more adaptable.";
      const doc = await open(p(original));
      const start = () => createDocxAgent(doc, { edits, trackChanges: true });
      const rewrite = await start().callTool("docx_edit", {
        ops: [{ op: "setText", block: "body/0", text: replacement }],
      });
      expect(rewrite.isError, rewrite.content[0]?.text).not.toBe(true);
      const paragraphs = [{ text: "New first paragraph." }, { text: "New second paragraph." }];
      const append = await start().callTool("docx_edit", {
        ops: [{ op: "insertParagraphs", paragraphs }],
      });
      expect(append.isError, append.content[0]?.text).not.toBe(true);
      const reopened = await openDocxAgentDocument(await doc.getDocxBytes());
      const { revisions } = await extractDocumentReview(reopened.getModel());
      expect(revisions.filter(r => r.scope === "text").map(r => [r.kind, r.text])).toEqual([
        ["deletion", original],
        ["insertion", replacement],
        ...paragraphs.map(({ text }) => ["insertion", text]),
      ]);
      expect(revisions.filter(r => r.scope === "paragraph_mark").map(r => r.kind)).toEqual([
        "insertion", "insertion",
      ]);
      expect(bodyTexts(reopened.getModel())).toEqual([replacement, ...paragraphs.map(p => p.text)]);
    }
  );

  it("keeps small edits to a paragraph precise when given the whole text", async () => {
    const doc = await open(p("Draft the initial plan for the meeting on Tuesday."));
    const agent = createDocxAgent(doc, { trackChanges: true });
    const result = await agent.callTool("docx_edit", {
      ops: [{ op: "setText", block: "body/0", text: "Draft the final plan for the meeting on Friday." }],
    });
    expect(result.isError).not.toBe(true);
    const reopened = await openDocxAgentDocument(await doc.getDocxBytes());
    const { revisions } = await extractDocumentReview(reopened.getModel());
    expect(revisions.map(r => [r.kind, r.text])).toEqual([
      ["deletion", "initial"], ["insertion", "final"],
      ["deletion", "Tuesday"], ["insertion", "Friday"],
    ]);
  });

  it("continues a pending replacement across turns and exports only the final wording", async () => {
    const doc = await open(p("Meet on Tuesday") + p("Notes"));
    const start = () => createDocxAgent(doc, { edits: "propose", trackChanges: { author: "Team" } });
    const replace = (find: string, replace: string) => ({
      ops: [{ op: "replaceText", block: "body/0", find, replace }],
    });
    const first = start();
    await first.callTool("docx_edit", replace("Tuesday", "Thursday"), "edit");
    const proposal = first.getProposal()!;
    await createDocxAgent(doc).callTool("docx_edit", {
      ops: [{ op: "setText", block: "body/1", text: "Updated notes" }],
    });
    const second = start();
    expect(second.getProposal()).toBe(proposal);
    const read = (await second.callTool("docx_read", {})).content[0]!.text;
    expect(read).toContain("Meet on Thursday");
    expect(read).toContain("Updated notes");
    expect((await second.callTool("docx_find", { query: "Thursday" })).structuredContent?.total).toBe(1);
    const result = await second.callTool("docx_edit", replace("Thursday", "Friday"), "edit");
    expect(result.isError).not.toBe(true);
    expect(bodyTexts(doc.getModel())).toEqual(["Meet on Tuesday", "Updated notes"]);
    const xml = await documentXml(await doc.getDocxBytes());
    expect(xml).toContain('w:author="Team"');
    expect(xml).toContain("Tuesday</w:delText>");
    expect(xml).toContain("Friday</w:t>");
    expect(xml).not.toContain("Thursday");
    expect(proposal.accept().ok).toBe(true);
    expect(bodyTexts(doc.getModel())).toEqual(["Meet on Friday", "Updated notes"]);
    expect(start().getProposal()).toBeUndefined();
    expect(doc.undo()).toBe(true);
    expect(bodyTexts(doc.getModel())).toEqual(["Meet on Tuesday", "Updated notes"]);
  });

  it("keeps another author's or differently authorized turn out of an open review", async () => {
    const doc = await open(p("Original"));
    const first = createDocxAgent(doc, { edits: "propose", trackChanges: { author: "A" } });
    await first.callTool("docx_edit", {
      ops: [{ op: "setText", block: "body/0", text: "Pending" }],
    });
    for (const other of [
      createDocxAgent(doc, { edits: "propose", trackChanges: { author: "B" } }),
      createDocxAgent(doc, { edits: "propose", trackChanges: { author: "A" }, operations: ["formatText"] }),
      createDocxAgent(doc, { edits: "propose", trackChanges: { author: "A" }, allowLoss: "all" }),
      createDocxAgent(doc, { edits: "propose", trackChanges: { author: "A" }, readOnly: true }),
      createDocxAgent(doc),
    ]) {
      expect(other.getProposal()).toBeUndefined();
      expect((await other.callTool("docx_read", {})).content[0]!.text).toContain("Original");
    }
    first.getProposal()!.discard();
    expect(createDocxAgent(doc, { edits: "propose", trackChanges: { author: "A" } }).getProposal()).toBeUndefined();
  });

  it.each(["propose", "apply"] as const)(
    "exports %s text edits with their author and original run formatting",
    async (edits) => {
      const doc = await open(
        '<w:p><w:r><w:t xml:space="preserve">Meet on </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>Tuesday</w:t></w:r></w:p>'
      );
      const agent = createDocxAgent(doc, {
        edits,
        trackChanges: { author: "Review & QA", date: "2026-01-01T00:00:00Z" },
      });
      const result = await agent.callTool("docx_edit", {
        ops: [
          {
            op: "replaceText",
            block: idAt(doc.getModel(), 0),
            find: "Tuesday",
            replace: "Thursday",
          },
        ],
      });
      expect(result.isError, result.content[0]?.text).not.toBe(true);
      const bytes = await doc.getDocxBytes();
      const xml = await documentXml(bytes);
      expect(xml).toMatch(
        /<w:del\b[^>]*w:author="Review &amp; QA"[^>]*>[\s\S]*?<w:delText[^>]*>Tuesday<\/w:delText>/
      );
      expect(xml).toMatch(
        /<w:ins\b[^>]*>[\s\S]*?<w:b\b[\s\S]*?>Thursday<\/w:t>/
      );
      expect(
        (
          await extractDocumentReview(
            (await openDocxAgentDocument(bytes)).getModel()
          )
        ).revisions.map(({ kind, author }) => ({ kind, author }))
      ).toEqual([
        { kind: "deletion", author: "Review & QA" },
        { kind: "insertion", author: "Review & QA" },
      ]);
      expect(bodyTexts(doc.getModel())).toEqual([
        edits === "propose" ? "Meet on Tuesday" : "Meet on Thursday",
      ]);
      if (edits === "propose") {
        agent.getProposal()!.discard();
        expect(await documentXml(await doc.getDocxBytes())).not.toContain(
          "<w:ins "
        );
      }
    }
  );
  it("tracks paragraph, style, and cell edits", async () => {
    const doc = await open(
      p("First") + p("Delete this") + table([["old"]]) + p("Last")
    );
    const agent = createDocxAgent(doc, { edits: "propose" });
    const node = doc.getModel().nodes[2]!;
    if (node.type !== "table") throw Error("Missing table");
    await agent.callTool("docx_edit", {
      ops: [
        {
          op: "replaceText",
          block: node.rows[0]!.cells[0]!.nodes[0]!.blockId,
          find: "old",
          replace: "new",
        },
        { op: "deleteBlock", block: idAt(doc.getModel(), 1) },
        {
          op: "setParagraphStyle",
          block: idAt(doc.getModel(), 0),
          align: "center",
        },
        { op: "insertParagraphs", paragraphs: [{ text: "Added" }] },
      ],
    });
    const xml = await documentXml(await doc.getDocxBytes());
    expect(xml).toContain("<w:pPrChange ");
    expect(xml).toMatch(/<w:delText[^>]*>Delete this<\/w:delText>/);
    expect(xml).toMatch(/<w:delText[^>]*>old<\/w:delText>/);
    expect(xml).toMatch(/<w:rPr><w:ins /);
    expect(xml).toMatch(/<w:rPr><w:del /);
  });
  it.each(["apply", "propose"] as const)(
    "combines %s edits to the same paragraph from two turns",
    async (edits) => {
      const doc = await open(p("First and last"));
      const block = idAt(doc.getModel(), 0);
      for (const [find, replace] of [
        ["First", "One"],
        ["last", "two"],
      ]) {
        const agent = createDocxAgent(doc, { edits, trackChanges: true });
        const result = await agent.callTool("docx_edit", {
          ops: [{ op: "replaceText", block, find, replace }],
        });
        expect(result.isError).not.toBe(true);
      }
      const xml = await documentXml(await doc.getDocxBytes());
      for (const word of ["First", "last"])
        expect(xml).toContain(">" + word + "</w:delText>");
      for (const word of ["One", "two"])
        expect(xml).toContain(">" + word + "</w:t>");
    }
  );
  it("preserves existing revisions elsewhere and exports finalized proposals as ordinary text", async () => {
    const doc = await open(
      '<w:p><w:ins w:id="42" w:author="Earlier"><w:r><w:t>Preserved</w:t></w:r></w:ins></w:p>' +
        p("Original")
    );
    const block = idAt(doc.getModel(), 1);
    const agent = createDocxAgent(doc, { edits: "propose" });
    await agent.callTool("docx_edit", {
      ops: [{ op: "setText", block, text: "Approved" }],
    });
    let xml = await documentXml(await doc.getDocxBytes());
    expect(xml).toContain('w:author="Earlier"');
    expect(xml).toContain('w:id="43"');
    expect(agent.getProposal()?.accept().ok).toBe(true);
    xml = await documentXml(await doc.getDocxBytes());
    expect(xml).toContain('w:author="Earlier"');
    expect(xml).not.toContain('w:author="Assistant"');
    expect(xml).toContain("Approved");
  });
  it("exports whole table deletions as reviewable rows", async () => {
    const doc = await open(
      p("Before") + table([["one"], ["two"]]) + p("After")
    );
    const agent = createDocxAgent(doc, { edits: "propose" });
    await agent.callTool("docx_edit", {
      ops: [{ op: "deleteBlock", block: idAt(doc.getModel(), 1) }],
    });
    const xml = await documentXml(await doc.getDocxBytes());
    expect(xml.match(/<w:trPr>\s*<w:del /g)).toHaveLength(2);
    expect(xml).toContain("one");
    expect(xml).toContain("two");
  });

  it("keeps conflicting proposals open and resumes export when one is discarded", async () => {
    const doc = await open(p("Original"));
    const block = idAt(doc.getModel(), 0);
    const first = createDocxAgent(doc, { edits: "propose" });
    const second = createDocxAgent(doc, { edits: "propose" });
    await first.callTool("docx_edit", {
      ops: [{ op: "setText", block, text: "First draft" }],
    });
    await second.callTool("docx_edit", {
      ops: [{ op: "setText", block, text: "Second draft" }],
    });
    await expect(doc.getDocxBytes()).rejects.toThrow(/overlap/);
    expect(first.getProposal()?.status).toBe("open");
    second.getProposal()!.discard();
    expect(await documentXml(await doc.getDocxBytes())).toContain(
      "First draft"
    );
  });
});
