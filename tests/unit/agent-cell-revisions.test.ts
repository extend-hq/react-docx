import { expect, it } from "vitest";
import { createDocxAgent, indexDocxBlocks, openDocxAgentDocument, paragraphText } from "@extend-ai/react-docx/agent";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { loadDocx, p, table } from "./agent-fixtures";

const cell = "body/0/row/0/cell/0/0";
const next = "body/0/row/0/cell/0/1";
const operations = [
  {
    name: "split", original: p("AlphaBeta"), expected: ["Alpha", "Beta"],
    ops: [{ op: "splitParagraph", block: cell, find: "Beta" }],
    marker: "<w:ins ",
  },
  {
    name: "join", original: p("Alpha") + p("Beta"), expected: ["Alpha Beta"],
    ops: [{ op: "joinParagraphs", block: cell, next, text: " " }],
    marker: "<w:del ",
  },
  {
    name: "formatted inserts", original: p("Middle"), expected: ["First", "Middle", "Last"],
    ops: [
      { op: "insertHtml", before: cell, rich: { html: "<p><b>First</b></p>" } },
      { op: "insertOoxml", after: cell, rich: { ooxml: p("Last") } },
    ],
    marker: "<w:ins ",
  },
];
for (const edits of ["apply", "propose"] as const) {
  it.each(operations)("tracks a cell $name in " + edits + " mode without replacing the row", async test => {
    const { pkg } = await loadDocx(table([[test.original, "Other"]]));
    const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const initial = store.getModel();
    const agent = createDocxAgent(store, { edits, trackChanges: true });
    const response = await agent.callTool("docx_edit", { ops: test.ops });
    expect(response.isError, response.content[0]?.text).toBeFalsy();
    expect(response.structuredContent?.refused).toEqual([]);
    const bytes = await store.getDocxBytes();
    const xml = (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
    expect(xml).toContain(test.marker);
    expect(xml).not.toMatch(/<w:cell(?:Ins|Del)\b|<w:trPr>\s*<w:(?:ins|del)\b/);
    const reopened = await openDocxAgentDocument(bytes);
    const values: string[] = [];
    let paragraph = "";
    for (const { node } of indexDocxBlocks(reopened.getModel()).entries) {
      if (node.type !== "paragraph") continue;
      paragraph += paragraphText(node);
      if (!node.paragraphMarkDeleted) {
        values.push(paragraph);
        paragraph = "";
      }
    }
    expect(paragraph).toBe("");
    expect(values).toEqual([...test.expected, "Other"]);
    if (edits === "propose") {
      expect(store.getModel()).toBe(initial);
      expect(agent.getProposal()?.accept().ok).toBe(true);
    }
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(initial);
  });
}
