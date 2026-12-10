import { describe, expect, it } from "vitest";
import { packageToArrayBuffer } from "@extend-ai/react-docx-ooxml-core";
import { createDocxAgent, openDocxAgentDocument, type DocxStreamText } from "@extend-ai/react-docx/agent";
import { bodyTexts, loadDocx, p } from "./agent-fixtures";

async function open() {
  const { pkg } = await loadDocx(p("Original"));
  return openDocxAgentDocument(await packageToArrayBuffer(pkg));
}

describe("backend agent extension", () => {
  it("streams complete words, pins the preview and exports the edit", async () => {
    const document = await open();
    const additions: DocxStreamText[] = [];
    const agent = createDocxAgent(document, { streaming: true, onStreamText: part => additions.push(part) });
    expect(agent.listTools().tools.map(tool => tool.name)).toContain("docx_edit");
    const stream = agent.stream!;
    const id = "edit";
    const text = "Café international 🙂";
    const input = { ops: [{ op: "insertParagraphs", paragraphs: [{ text }] }] };
    const json = JSON.stringify(input);
    const boundary = json.indexOf("national");
    stream.handle({ type: "tool-start", name: "docx_edit", id });
    stream.handle({ type: "tool-input-delta", id, delta: json.slice(0, boundary) });
    stream.flush();
    expect(bodyTexts(document.getModel())).toEqual(["Original", "Café "]);
    stream.handle({ type: "tool-start", name: "docx_edit", id });
    stream.handle({ type: "tool-input-delta", id, delta: json.slice(boundary) });
    stream.flush();
    const block = document.getModel().nodes[1]!.blockId;
    expect(additions).toEqual([{ block, start: 0, text: "Café " }, { block, start: 5, text: "international 🙂" }]);
    const [result, replay] = await Promise.all([
      agent.callTool("docx_edit", input, id),
      agent.callTool("docx_edit", input, id),
    ]);
    expect(result.isError).toBeUndefined();
    expect(replay).toEqual(result);
    stream.handle({ type: "tool-start", name: "docx_edit", id });
    stream.handle({ type: "tool-input-delta", id, delta: json });
    stream.flush();
    expect(bodyTexts(document.getModel())).toEqual(["Original", text]);
    stream.settle();
    expect(document.getModel().nodes[1]!.blockId).toBe(block);
    expect(document.undo()).toBe(true);
    expect(bodyTexts(document.getModel())).toEqual(["Original"]);
    expect(document.redo()).toBe(true);
    const reopened = await openDocxAgentDocument(await document.getDocxBytes());
    expect(bodyTexts(reopened.getModel())).toEqual(["Original", text]);
  });

  it("rolls back an interrupted stream and ignores late input and execution", async () => {
    const document = await open();
    const controller = new AbortController();
    const agent = createDocxAgent(document, { streaming: true, signal: controller.signal });
    const input = { ops: [{ op: "insertParagraphs", paragraphs: [{ text: "In progress" }] }] };
    agent.stream!.handle({ type: "tool-start", name: "docx_edit", id: "a" });
    const delta = { type: "tool-input-delta", id: "a", delta: JSON.stringify(input) } as const;
    agent.stream!.handle(delta);
    agent.stream!.flush();
    expect(bodyTexts(document.getModel())).toHaveLength(2);
    controller.abort();
    agent.stream!.handle(delta);
    agent.stream!.flush();
    expect((await agent.callTool("docx_edit", input, "a")).isError).toBe(true);
    expect(bodyTexts(document.getModel())).toEqual(["Original"]);
    expect(document.undo()).toBe(false);
  });

  it("supports proposal and read-only turns", async () => {
    const document = await open();
    const readonly = createDocxAgent(document, { readOnly: true, streaming: true });
    expect(readonly.listTools().tools.map(tool => tool.name)).not.toContain("docx_edit");
    const agent = createDocxAgent(document, { edits: "propose", streaming: true });
    expect(agent.stream).toBeUndefined();
    const input = { ops: [{ op: "insertParagraphs", paragraphs: [{ text: "Proposed" }] }] };
    expect((await agent.callTool("docx_edit", input)).isError).toBeUndefined();
    expect(bodyTexts(document.getModel())).toEqual(["Original"]);
    expect(agent.getProposal()?.accept().ok).toBe(true);
    expect(bodyTexts(document.getModel())).toEqual(["Original", "Proposed"]);
  });
});
