import { describe, expect, it } from "vitest";
import {
  createDocxAgent,
  openDocxAgentDocument,
  readDocx,
  type DocxAgent,
  type DocxOp,
} from "@extend-ai/react-docx/agent";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { loadDocx, p, table } from "./agent-fixtures";

const imageAssets = {
  mark: {
    dataBase64: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==",
    alt: "Office mark",
  },
};

async function run(agent: DocxAgent, ops: DocxOp[]) {
  const result = await agent.callTool("docx_edit", { ops });
  expect(result.structuredContent?.refused, result.content[0]?.text).toEqual([]);
  expect(JSON.stringify(result)).not.toContain(imageAssets.mark.dataBase64);
}

async function open() {
  const { pkg } = await loadDocx(p("Overview") + p("Results") + table([["Name", "Count"], ["Orders", "3"]]));
  return openDocxAgentDocument(await packageToArrayBuffer(pkg));
}

describe("document editing across agent turns", () => {
  it("targets a new header and note by their returned ids, approves the batch and reopens twice", async () => {
    const doc = await open();
    const original = doc.getModel();
    const options = { edits: "propose", imageAssets } as const;
    const agent = createDocxAgent(doc, options);
    await run(agent, [
      { op: "setPageSetup", block: "body/0", pageSetup: { orientation: "landscape" } },
      { op: "setHeaderFooter", headerFooter: { type: "header" }, text: "Draft" },
      { op: "setHeaderFooter", headerFooter: { type: "footer", align: "right" }, text: "Page {PAGE} of {NUMPAGES}" },
      { op: "insertNote", block: "body/1", note: { kind: "footnote" }, text: "Provisional" },
      { op: "formatTableRows", block: "body/2", range: "r1", table: { isHeader: true } },
    ]);
    const followup = createDocxAgent(doc, options);
    const single = async (story: string) => {
      const result = await followup.callTool("docx_read", { story });
      const blocks = result.structuredContent?.blocks as { id: string }[];
      expect(blocks).toHaveLength(1);
      return blocks[0]!.id;
    };
    const header = await single("header");
    const note = await single("footnote");
    await run(followup, [
      { op: "replaceText", block: header, find: "Draft", replace: "Approved" },
      { op: "insertImage", block: header, image: { assetId: "mark", widthPx: 24, heightPx: 24 } },
      { op: "setText", block: note, text: "Confirmed" },
      { op: "addBookmark", block: "body/0", field: { name: "Summary" }, find: "Overview" },
    ]);
    const proposal = followup.getProposal()!;
    expect(agent.getProposal()).toBe(proposal);
    expect(proposal.requiresAcceptance).toBe(true);
    expect(JSON.stringify(proposal.getSnapshot())).not.toContain(imageAssets.mark.dataBase64);
    expect(doc.getModel()).toBe(original);
    const pending = await openDocxAgentDocument(await doc.getDocxBytes());
    expect(readDocx(pending.getModel(), { story: "header" }).blocks).toHaveLength(0);
    const accepted = proposal.accept();
    expect(accepted).toMatchObject({ ok: true });
    expect(doc.undo()).toBe(true);
    expect(doc.getModel()).toBe(original);
    expect(doc.redo()).toBe(true);
    const one = await openDocxAgentDocument(await doc.getDocxBytes());
    const two = await openDocxAgentDocument(await one.getDocxBytes());
    const model = two.getModel();
    expect(readDocx(model, { story: "header" }).blocks[0]).toMatchObject({ images: 1, text: "Approved" });
    expect(readDocx(model, { story: "footnote" }).blocks[0]?.text).toContain("Confirmed");
    expect(readDocx(model, { story: "footer" }).text).toContain("Page");
    const pkg = await parseDocx(await two.getDocxBytes());
    const content = pkg.parts.get("word/document.xml")!.content;
    expect(content).toContain("w:tblHeader");
    expect(content).toContain('w:name="Summary"');
    expect(content).toContain('w:orient="landscape"');
    expect(pkg.binaryAssets.size).toBeGreaterThan(0);
    expect(model.metadata.warnings).toEqual([]);
  });

  it("keeps approval-only edits out of Word markup when discarded", async () => {
    const doc = await open();
    const initial = doc.getModel();
    const agent = createDocxAgent(doc, { edits: "propose", trackChanges: true, imageAssets });
    await run(agent, [
      { op: "insertImage", block: "body/1", image: { assetId: "mark" } },
      { op: "mergeTableCells", block: "body/2", range: "r1" },
      { op: "setText", block: "body/0", text: "Revised overview" },
    ]);
    agent.getProposal()!.discard();
    expect(doc.getModel()).toBe(initial);
    const pkg = await parseDocx(await doc.getDocxBytes());
    expect(pkg.binaryAssets.size).toBe(0);
    expect(pkg.parts.get("word/document.xml")!.content).not.toMatch(/gridSpan|w:ins\b|Revised overview/);
  });
});
