import { describe, expect, it, vi } from "vitest";
import { packageToArrayBuffer } from "@extend-ai/react-docx-ooxml-core";
import { createDocxAgent, openDocxAgentDocument, type DocxStreamText } from "@extend-ai/react-docx/agent";
import { bodyTexts, loadDocx, p, savedBody, table } from "./agent-fixtures";
import { indexDocxBlocks, paragraphText } from "@extend-ai/react-docx-agent";

async function open() {
  const { pkg } = await loadDocx(p("Original"));
  return openDocxAgentDocument(await packageToArrayBuffer(pkg));
}

describe("backend agent extension", () => {
  it("paces a buffered replacement at the selected occurrence and preserves its surrounding runs", async () => {
    const { pkg } = await loadDocx('<w:p><w:r><w:t>left repeat / </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>repeat</w:t></w:r><w:r><w:t> / right</w:t></w:r></w:p>');
    const bytes = await packageToArrayBuffer(pkg);
    const document = await openDocxAgentDocument(bytes);
    const twin = await openDocxAgentDocument(bytes);
    const block = document.getModel().nodes[0]!.blockId!;
    const replace = "three bright new words";
    const input = { ops: [{ replace, find: "repeat", block, occurrence: 2, op: "replaceText" }] };
    const additions: DocxStreamText[] = [];
    const states: string[] = [];
    const agent = createDocxAgent(document, { streaming: true, onStreamText(part) {
      additions.push(part);
      states.push(bodyTexts(document.getModel())[0]!);
    } });
    const expected = await createDocxAgent(twin).callTool("docx_edit", input);
    vi.useFakeTimers();
    try {
      const pending = agent.callTool("docx_edit", input, "call");
      await vi.advanceTimersByTimeAsync(1);
      expect(states).toEqual(["left repeat / three / right"]);
      await vi.runAllTimersAsync();
      expect((await pending).isError).toBe(expected.isError);
    } finally { vi.useRealTimers(); }
    let start = "left repeat / ".length;
    for (const addition of additions) {
      expect(addition).toMatchObject({ block, start });
      start += addition.text.length;
    }
    expect(additions.map(part => part.text).join("")).toBe(replace);
    expect(states).toHaveLength(4);
    expect(states.every(text => text.startsWith("left repeat / ") && text.endsWith(" / right"))).toBe(true);
    expect(await savedBody(document.getModel(), pkg)).toBe(await savedBody(twin.getModel(), pkg));
    expect(document.undo()).toBe(true);
    expect(bodyTexts(document.getModel())).toEqual(["left repeat / repeat / right"]);
    expect(document.undo()).toBe(false);
    expect(document.redo()).toBe(true);
    const reopened = await openDocxAgentDocument(await document.getDocxBytes());
    expect(bodyTexts(reopened.getModel())).toEqual(states.slice(-1));
  });

  it("streams only the changed text of a paragraph rewrite and leaves an identical rewrite alone", async () => {
    const { pkg } = await loadDocx(p("Keep old ending."));
    const document = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const block = document.getModel().nodes[0]!.blockId!;
    const arrivals: DocxStreamText[] = [];
    const states: string[] = [];
    const agent = createDocxAgent(document, { streaming: true, onStreamText(part) {
      arrivals.push(part);
      states.push(bodyTexts(document.getModel())[0]!);
    } });
    const text = "Keep two new words ending.";
    const input = { ops: [{ op: "setText", block, text }] };
    const json = JSON.stringify(input);
    const split = json.indexOf("two");
    const live = agent.stream!;
    live.handle({ type: "tool-start", id: "a", name: "docx_edit" });
    live.handle({ type: "tool-input-delta", id: "a", delta: json.slice(0, split) });
    live.flush();
    expect(document.getRevision()).toBe(0);
    live.handle({ type: "tool-input-delta", id: "a", delta: json.slice(split) });
    expect((await agent.callTool("docx_edit", input, "a")).isError).toBeUndefined();
    expect(states).toEqual(["Keep two ending.", "Keep two new ending.", text]);
    expect(arrivals.map(part => part.text).join("")).toBe("two new words");
    expect(arrivals[0]?.start).toBe(5);
    const revision = document.getRevision();
    await agent.callTool("docx_edit", input, "b");
    expect(document.getRevision()).toBe(revision);
  });

  it.each(["abort", "abandon", "settle"] as const)("rolls back a buffered call interrupted by %s", async how => {
    const document = await open();
    const controller = new AbortController();
    const agent = createDocxAgent(document, { streaming: true, signal: controller.signal, onStreamText() {
      if (how === "abort") controller.abort();
      else if (how === "abandon") agent.stream!.handle({ type: "tool-abandoned", id: "a" });
      else agent.stream!.settle();
    } });
    const input = { ops: [{ op: "insertParagraphs", paragraphs: [{ text: "One two three four five" }] }] };
    expect((await agent.callTool("docx_edit", input, "a")).isError).toBe(true);
    agent.stream!.flush();
    expect(bodyTexts(document.getModel())).toEqual(["Original"]);
    expect(document.undo()).toBe(false);
    expect(agent.stream!.getWriting()).toEqual([]);
  });

  it("keeps concurrent complete calls independent when the harness omits IDs", async () => {
    const document = await open();
    const agent = createDocxAgent(document, { streaming: true });
    const texts = ["One new paragraph.", "Another new paragraph."];
    const results = await Promise.all(texts.map(text => agent.callTool("docx_edit", {
      ops: [{ op: "insertParagraphs", paragraphs: [{ text }] }],
    })));
    expect(results.every(result => !result.isError)).toBe(true);
    expect(bodyTexts(document.getModel()).slice(1).sort()).toEqual([...texts].sort());
    expect(document.undo()).toBe(true);
    expect(bodyTexts(document.getModel())).toEqual(["Original"]);
  });

  it("preserves a simultaneous edit to another table cell when a rewrite stops", async () => {
    const { pkg } = await loadDocx(table([["first", "second"]]));
    const document = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const [first, second] = indexDocxBlocks(document.getModel()).entries.filter(entry => entry.node.type === "paragraph");
    const agent = createDocxAgent(document, { streaming: true });
    const live = agent.stream!;
    live.handle({ type: "tool-start", id: "a", name: "docx_edit" });
    live.handle({ type: "tool-input", id: "a", input: { ops: [{ op: "setText", block: first!.id, text: "In progress" }] } });
    live.flush();
    const read = () => indexDocxBlocks(document.getModel()).entries.flatMap(entry => entry.node.type === "paragraph" ? [paragraphText(entry.node)] : []);
    expect(read()).toEqual(["In progress", "second"]);
    await createDocxAgent(document).callTool("docx_edit", { ops: [{ op: "setText", block: second!.id, text: "Another edit" }] });
    live.settle();
    expect(read()).toEqual(["first", "Another edit"]);
  });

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

  it("requires a fresh review by default even after a follow-up reads or tries to edit", async () => {
    const document = await open();
    const block = document.getModel().nodes[0]!.blockId!;
    const agent = createDocxAgent(document, { edits: "propose" });
    await agent.callTool("docx_edit", { ops: [{ op: "setText", block, text: "Suggested" }] });
    const proposal = agent.getProposal()!;
    await createDocxAgent(document).callTool("docx_edit", { ops: [{ op: "setText", block, text: "Newer wording" }] });
    const followUp = createDocxAgent(document, { edits: "propose" });
    expect((await followUp.callTool("docx_read", {})).isError).toBe(true);
    expect((await followUp.callTool("docx_find", { query: "Suggested" })).isError).toBe(true);
    expect((await followUp.callTool("docx_edit", {
      ops: [{ op: "setText", block, text: "Another suggestion" }],
    })).isError).toBe(true);
    expect(proposal.getSnapshot().edits[0]?.before).toBe("Original");
    expect(proposal.accept().ok).toBe(false);
    expect(bodyTexts(document.getModel())).toEqual(["Newer wording"]);
    expect(proposal.getSnapshot()).toMatchObject({ status: "open", edits: [{ before: "Newer wording", after: "Suggested" }] });
    expect(proposal.accept().ok).toBe(true);
    expect(document.undo()).toBe(true);
    expect(bodyTexts(document.getModel())).toEqual(["Newer wording"]);
  });

  it("allows explicit replay against changed text", async () => {
    const document = await open();
    const agent = createDocxAgent(document, { edits: "propose" });
    const rewrite = (text: string) => ({ ops: [{ op: "setText", block: "body/0", text }] });
    await agent.callTool("docx_edit", rewrite("Suggested"));
    await createDocxAgent(document).callTool("docx_edit", rewrite("Changed"));
    expect(agent.getProposal()!.accept({ matchReview: false }).ok).toBe(true);
    expect(bodyTexts(document.getModel())).toEqual(["Suggested"]);
  });

  it("accepts only checked edits by default and leaves an invalid selection open", async () => {
    const { pkg } = await loadDocx(p("First") + p("Second"));
    const document = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const agent = createDocxAgent(document, { edits: "propose" });
    await agent.callTool("docx_edit", {
      ops: [
        { op: "setText", block: "body/0", text: "One" },
        { op: "setText", block: "body/1", text: "Two" },
      ],
    });
    const proposal = agent.getProposal()!;
    proposal.setSelected(0, false);
    proposal.setSelected(1, false);
    expect(proposal.accept().ok).toBe(false);
    proposal.setSelected(1, true);
    for (const only of [[], [-1], [1, 2], [0.5]]) {
      expect(proposal.accept({ only }).ok).toBe(false);
    }
    expect(proposal.status).toBe("open");
    expect(document.canUndo()).toBe(false);
    expect(bodyTexts(document.getModel())).toEqual(["First", "Second"]);
    expect(proposal.accept().ok).toBe(true);
    expect(proposal.getSnapshot().acceptedIndices).toEqual([1]);
    expect(bodyTexts(document.getModel())).toEqual(["First", "Two"]);
    expect(document.undo()).toBe(true);
    expect(bodyTexts(document.getModel())).toEqual(["First", "Second"]);
  });

  it("allows an explicit selection to override the checkboxes once", async () => {
    const document = await open();
    const agent = createDocxAgent(document, { edits: "propose" });
    await agent.callTool("docx_edit", {
      ops: [{ op: "insertParagraphs", paragraphs: [{ text: "Extra" }] }],
    });
    const proposal = agent.getProposal()!;
    proposal.setSelected(0, false);
    expect(proposal.accept({ only: [0, 0] }).ok).toBe(true);
    expect(proposal.getSnapshot().acceptedIndices).toEqual([0]);
    expect(bodyTexts(document.getModel())).toEqual(["Original", "Extra"]);
  });

  it("keeps dependent edits pending when their prerequisite is unchecked", async () => {
    const document = await open();
    const agent = createDocxAgent(document, { edits: "propose" });
    const block = document.getModel().nodes[0]!.blockId!;
    await agent.callTool("docx_edit", { ops: [
      { op: "setText", block, text: "Intermediate" },
      { op: "setText", block, text: "Final" },
    ] });
    const proposal = agent.getProposal()!;
    proposal.setSelected(0, false);
    expect(proposal.getSnapshot().edits.map(item => item.before)).toEqual(["Original", "Intermediate"]);
    expect(proposal.accept().ok).toBe(false);
    expect(document.canUndo()).toBe(false);
    proposal.setSelected(0, true);
    expect(proposal.accept().ok).toBe(true);
    expect(proposal.getSnapshot().acceptedIndices).toEqual([0, 1]);
    expect(bodyTexts(document.getModel())).toEqual(["Final"]);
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
