import { describe, expect, it, vi } from "vitest";
import { createDocxMemoryStore, type DocxDocumentStore } from "@extend-ai/react-docx-agent";
import { createAgentChat, type ChatAssistantMessage } from "../../apps/playground/src/agent/chat";
import { AgentHarnessError, type AgentModelConfig, type AgentTurnRequest } from "../../apps/playground/src/agent/types";
import { getDocxEditorStore } from "../../packages/react-viewer/src/editor";
import { bodyTexts, idAt, loadDocx, p } from "./agent-fixtures";
import { captureEditor } from "./editor-fixtures";

const CONFIG: AgentModelConfig = {
  harness: "anthropic-sdk", provider: "anthropic", model: "test-model", apiKey: "test-key",
};
const APPLY = { readOnly: false, streamEdits: false };

async function open() {
  const { model } = await loadDocx(p("Alpha") + p("Bravo"));
  const store = createDocxMemoryStore(model);
  return { store, ...chatOver(store) };
}

function chatOver(store: DocxDocumentStore) {
  const respond = vi.fn<(turn: AgentTurnRequest) => Promise<void>>();
  const reset = vi.fn();
  const createConversation = vi.fn(() => ({
    reset,
    async send(turn: AgentTurnRequest) {
      await respond(turn);
      return { stopReason: "done" as const };
    },
  }));
  const chat = createAgentChat({
    store, loadHarness: async () => ({ createConversation }), describe: config => config.model,
  });
  const replies = () => chat.getState().messages.filter(
    (message): message is ChatAssistantMessage => message.role === "assistant"
  );
  return { chat, respond, createConversation, reset, replies };
}

async function call(turn: AgentTurnRequest, id: string, name: string, input: unknown) {
  const tool = turn.tools.find(tool => tool.name === name)!;
  turn.onEvent({ type: "tool-start", id, name });
  turn.onEvent({ type: "tool-input-delta", id, delta: JSON.stringify(input) });
  turn.onEvent({ type: "tool-input", id, input });
  const result = await tool.execute(input, { turnId: turn.turnId, toolCallId: id });
  turn.onEvent({ type: "tool-result", id, result });
  return result;
}

describe("playground agent chat", () => {
  it("names headers and footers in the transcript and can undo their creation", async () => {
    const { store, chat, respond, replies } = await open();
    respond.mockImplementationOnce(async turn => {
      await call(turn, "add", "docx_edit", { ops: [
        { op: "setHeaderFooter", headerFooter: { type: "header" }, text: "Status" },
        { op: "setHeaderFooter", headerFooter: { type: "footer" }, text: "Internal" },
      ] });
    });
    await chat.send("Set header and footer", CONFIG, APPLY);
    const message = replies()[0];
    expect(message.changes.map(edit => edit.preview)).toEqual(
      expect.arrayContaining(["Header · Status", "Footer · Internal"])
    );
    expect(chat.revert(message.id)).toBe(true);
    expect(store.getModel().metadata.headerSections).toHaveLength(0);
    expect(store.getModel().metadata.footerSections).toHaveLength(0);
    expect(bodyTexts(store.getModel())).toEqual(["Alpha", "Bravo"]);
  });

  it("offers local images by ID in attachment order for a single message", async () => {
    const { store, chat, respond, replies } = await open();
    const png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
    const names = ["private-1.png", "private-2.png"];
    await chat.attachImages(names.map(name => new File([Buffer.from(png, "base64")], name)));
    expect(chat.getState().images?.map(image => image.status)).toEqual(["ready", "ready"]);
    expect(JSON.stringify(chat.getState())).not.toContain(png);
    await chat.send("Insert", CONFIG, { ...APPLY, trackChanges: true });
    await chat.send("Insert", CONFIG, { ...APPLY, readOnly: true });
    expect(respond).not.toHaveBeenCalled();
    const input = {
      ops: [{ op: "insertImage", block: idAt(store.getModel(), 0), image: { assetId: "image-2" } }],
    };
    respond.mockImplementationOnce(async turn => {
      expect(turn.context).toContain("image-1, image-2");
      expect(JSON.stringify(turn)).not.toMatch(/private-[12]/);
      expect(JSON.stringify(turn)).not.toContain(png);
      expect((await call(turn, "add", "docx_edit", input)).isError).toBeFalsy();
    });
    await chat.send("Insert the second image", CONFIG, APPLY);
    expect(chat.getState().images).toBeUndefined();
    expect(chat.getState().messages[0]).toMatchObject({ imageNames: names });
    expect(replies()[0].status).toBe("done");
    expect(JSON.stringify(replies()[0].parts)).not.toContain(png);
    expect(store.getModel().nodes[0]).toMatchObject({ children: [{ type: "text" }, { type: "image" }] });
    await chat.send("Next", CONFIG, APPLY);
    const next = respond.mock.calls[1]![0];
    expect(JSON.stringify(next)).not.toContain("image-2");
    expect((await next.tools.find(tool => tool.name === "docx_edit")!.execute(input)).isError).toBe(true);
  });

  it("blocks invalid images and ignores image loads after removal or a document change", async () => {
    const { store, chat, respond } = await open();
    await chat.attachImages([new File(["bad"], "invalid.png")]);
    expect(chat.getState().images?.[0].status).toBe("failed");
    await chat.send("Insert", CONFIG, APPLY);
    expect(respond).not.toHaveBeenCalled();
    chat.removeImage(chat.getState().images![0].id);
    expect(chat.getState().images).toBeUndefined();
    const { model } = await loadDocx(p("Replacement"));
    for (const action of ["remove", "reset", "load"]) {
      const loading = chat.attachImages([new File(["data"], "pending.png")]);
      const current = chat.getState().images![0];
      expect(current.status).toBe("loading");
      if (action === "remove") chat.removeImage(current.id);
      if (action === "reset") chat.reset();
      if (action === "load") store.load(model);
      await loading;
      expect(chat.getState().images).toBeUndefined();
    }
  });

  it("offers one reference to the next turn without exposing its name or changing either document", async () => {
    const { store, chat, respond } = await open();
    const { model } = await loadDocx(p("Earlier text"));
    const current = store.getModel();
    await chat.attachReference({ name: "prior.docx", load: async () => model });
    expect(chat.getState().reference?.status).toBe("ready");
    await chat.send("Compare", CONFIG, { ...APPLY, readOnly: true });
    const turn = respond.mock.calls[0]![0];
    expect(turn.tools.map(tool => tool.name)).toEqual(["docx_read", "docx_find"]);
    expect([turn.system, turn.prompt, turn.context].join(" ")).not.toContain("prior.docx");
    expect(chat.getState().messages[0]).toMatchObject({ referenceName: "prior.docx" });
    expect(chat.getState().reference).toBeUndefined();
    const read = turn.tools.find(tool => tool.name === "docx_read")!;
    expect((await read.execute({ reference: true })).content[0]?.text).toContain("Earlier text");
    expect((await read.execute({})).content[0]?.text).toContain("Alpha");
    await chat.send("Summarize", CONFIG, APPLY);
    const second = respond.mock.calls[1]![0].tools.find(tool => tool.name === "docx_read")!;
    expect((await second.execute({ reference: true })).isError).toBe(true);
    expect(store.getModel()).toBe(current);
    expect(bodyTexts(model)).toEqual(["Earlier text"]);
  });

  it.each(["remove", "replace", "reset", "load", "dispose"])("ignores a late reference parse after %s", async action => {
    const { store, chat, respond } = await open();
    const model = store.getModel();
    let finish!: (value: typeof model) => void;
    let signal!: AbortSignal;
    const loading = chat.attachReference({ name: "slow.docx", load: controller => {
      signal = controller;
      return new Promise(resolve => { finish = resolve; });
    } });
    await chat.send("Compare", CONFIG, APPLY);
    expect(respond).not.toHaveBeenCalled();
    if (action === "load") store.load((await loadDocx(p("Replacement"))).model);
    if (action === "reset") chat.reset();
    if (action === "dispose") chat.dispose();
    if (action === "remove") await chat.attachReference();
    if (action === "replace") await chat.attachReference({ name: "new.docx", load: async () => model });
    expect(signal.aborted).toBe(true);
    finish(model);
    await loading;
    if (action === "replace") expect(chat.getState().reference).toEqual({ name: "new.docx", status: "ready" });
    else if (action !== "dispose") expect(chat.getState().reference).toBeUndefined();
  });

  it("blocks a failed attachment until it is replaced or removed", async () => {
    const { chat, respond } = await open();
    await chat.attachReference({ name: "broken.docx", load: async () => { throw new Error(); } });
    expect(chat.getState().reference?.status).toBe("failed");
    await chat.send("Compare", CONFIG, APPLY);
    expect(respond).not.toHaveBeenCalled();
    await chat.attachReference();
    await chat.send("Summarize", CONFIG, APPLY);
    expect(respond).toHaveBeenCalledTimes(1);
  });

  it.each(["keep", "apply", "propose", "stale"])("handles an insertion decision without recreating the paragraph (%s)", async mode => {
    const { model } = await loadDocx('<w:p><w:ins w:id="4" w:author="A"><w:r><w:t>Tuesday</w:t></w:r></w:ins><w:r><w:t> meeting</w:t></w:r></w:p>');
    const store = createDocxMemoryStore(model);
    const { chat, respond, replies } = chatOver(store);
    const block = idAt(store.getModel(), 0);
    respond.mockImplementationOnce(async turn => {
      await call(turn, "edit", "docx_edit", { ops: [{ op: "replaceText", block, find: "Tuesday", replace: "Friday" }] });
    });
    await chat.send("Move the meeting to Friday", CONFIG, { ...APPLY, proposeEdits: mode === "propose" });
    const conflict = replies()[0].conflicts![0];
    expect(conflict.insertions).toEqual([{ id: "4", author: "A", text: "Tuesday" }]);
    expect(store.getModel()).toBe(model);
    if (mode === "stale") {
      const changed = await loadDocx(p("New meeting"));
      store.commit(() => changed.model);
    }
    const before = store.getModel();
    conflict.decide(mode !== "keep");
    if (mode === "apply") {
      expect(bodyTexts(store.getModel())).toEqual(["Friday meeting"]);
      expect(chat.revert(replies()[0].id)).toBe(true);
      expect(store.getModel().nodes[0].sourceXml).toContain('w:id="4"');
    } else if (mode === "propose") {
      expect(bodyTexts(store.getModel())).toEqual(["Tuesday meeting"]);
      expect(store.getModel().nodes[0].sourceXml).not.toContain('w:id="4"');
      expect(bodyTexts(replies()[0].proposal!.preview)).toEqual(["Friday meeting"]);
      replies()[0].proposal!.discard();
      expect(bodyTexts(store.getModel())).toEqual(["Tuesday meeting"]);
    } else {
      expect(store.getModel()).toBe(before);
    }
    const after = store.getModel();
    conflict.decide(true);
    expect(store.getModel()).toBe(after);
  });

  it("assembles streamed events, usage and document changes into one reply", async () => {
    const { store, chat, respond, replies } = await open();
    const block = idAt(store.getModel(), 1);
    const input = { ops: [{ op: "setText", block, text: "Edited" }] };
    respond.mockImplementationOnce(async turn => {
      for (const delta of ["Checking", " now"]) turn.onEvent({ type: "reasoning", delta });
      for (const delta of ["Let me ", "look."]) turn.onEvent({ type: "text", delta });
      await call(turn, "read", "docx_read", {});
      await call(turn, "edit", "docx_edit", input);
      turn.onEvent({ type: "text", delta: "Done." });
      turn.onEvent({ type: "usage", inputTokens: 1200, outputTokens: 34 });
    });
    await chat.send("  Fix Bravo  ", CONFIG, APPLY);
    const turn = respond.mock.calls[0]![0];
    expect(turn).toMatchObject({ prompt: "Fix Bravo", config: CONFIG, system: expect.stringContaining("docx_edit") });
    expect(chat.getState().messages[0]).toMatchObject({ role: "user", text: "Fix Bravo" });
    expect(replies()).toMatchObject([{
      turnId: turn.turnId, model: CONFIG.model, status: "done", stopReason: "done",
      parts: [
        { type: "reasoning", text: "Checking now", done: true },
        { type: "text", text: "Let me look." },
        { type: "tool", name: "docx_read", state: "done" },
        { type: "tool", name: "docx_edit", state: "done", input },
        { type: "text", text: "Done." },
      ],
      changes: [{ block, change: "changed", preview: "Edited" }],
      usage: { inputTokens: 1200, outputTokens: 34 },
    }]);
    expect(bodyTexts(store.getModel())).toEqual(["Alpha", "Edited"]);
  });

  it("sends selection context and limits a read-only turn to read tools", async () => {
    const { model } = await loadDocx(p("Alpha one"));
    const block = idAt(model, 0);
    const { chat, respond } = chatOver({
      ...createDocxMemoryStore(model),
      view: {
        reveal: () => true, select: () => true,
        getContext: () => ({
          visibleBlocks: [block], selection: { start: { block, offset: 0 }, end: { block, offset: 5 } },
        }),
      },
    });
    expect(chat.getSelection()).toBe("Alpha");
    await chat.send("Explain this", CONFIG, { ...APPLY, readOnly: true });
    const turn = respond.mock.calls[0]![0];
    expect(turn.prompt).toBe("Explain this");
    expect(turn.context).toMatch(/^<document_context>\n[\s\S]*"Alpha"[\s\S]*\n<\/document_context>$/);
    expect(turn.tools.map(tool => tool.name)).toEqual(["docx_read", "docx_find"]);
    expect(turn.system).toContain("cannot change the document");
  });

  it.each([true, false])("shows pending text only with streaming enabled (%s) and rolls it back on stop", async streamEdits => {
    const { model } = await loadDocx(p("Original"));
    const store = getDocxEditorStore(captureEditor(model));
    const { chat, respond, replies } = chatOver(store);
    respond.mockImplementationOnce(async turn => {
      const id = "pending";
      turn.onEvent({ type: "tool-start", id, name: "docx_edit" });
      turn.onEvent({ type: "tool-input-delta", id, delta: '{"ops":[{"op":"insertParagraphs","paragraphs":[{"text":"Added some words ' });
      await new Promise<void>(resolve => turn.signal.addEventListener("abort", () => resolve(), { once: true }));
      turn.onEvent({ type: "tool-abandoned", id });
      throw turn.signal.reason;
    });
    const pending = chat.send("Write", CONFIG, { ...APPLY, streamEdits });
    await vi.waitFor(() => expect(respond).toHaveBeenCalledOnce());
    try {
      if (streamEdits) {
        await vi.waitFor(() => expect(chat.getState().writing).toHaveLength(1));
        expect(bodyTexts(store.getModel())[1]).toContain("Added");
      } else {
        expect(chat.getState().writing).toEqual([]);
        expect(bodyTexts(store.getModel())).toEqual(["Original"]);
      }
    } finally {
      chat.stop();
      await pending;
    }
    expect(bodyTexts(store.getModel())).toEqual(["Original"]);
    expect(store.canUndo()).toBe(false);
    expect(chat.getState()).toMatchObject({ running: false, writing: [] });
    expect(replies()[0]).toMatchObject({ status: "stopped", changes: [], parts: [{ state: "abandoned" }] });
  });

  it("commits streamed insertions to the editor and records them on the reply", async () => {
    const { model } = await loadDocx(p("Original"));
    const store = getDocxEditorStore(captureEditor(model));
    const { chat, respond, replies } = chatOver(store);
    const input = { ops: [{ op: "insertParagraphs", paragraphs: [{ text: "New text" }] }] };
    respond.mockImplementationOnce(async turn => { await call(turn, "insert", "docx_edit", input); });
    await chat.send("Insert", CONFIG, { ...APPLY, streamEdits: true });
    expect(bodyTexts(store.getModel())).toEqual(["Original", "New text"]);
    expect(replies()[0]!.changes).toEqual([{ block: idAt(store.getModel(), 1), change: "created", preview: "New text" }]);
    expect(chat.getState().writing).toEqual([]);
    expect(store.undo()).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual(["Original"]);
    expect(store.canUndo()).toBe(false);
  });

  it("restores the original marked paragraphs when undoing a streamed append", async () => {
    const { chat, store, respond, replies } = await open();
    const tracked = { ...APPLY, streamEdits: true, trackChanges: true };
    const append = async (...texts: string[]) => {
      respond.mockImplementationOnce(async turn => {
        await call(turn, "edit", "docx_edit", { ops: [
          { op: "insertParagraphs", paragraphs: texts.map(text => ({ text })) },
        ] });
      });
      await chat.send("Append", CONFIG, tracked);
    };
    await append("First ending");
    const before = store.getModel();
    await append("Next ending", "Last ending");
    expect(bodyTexts(store.getModel())).toEqual(["Alpha", "Bravo", "First ending", "Next ending", "Last ending"]);
    expect(chat.revert(replies()[1]!.id)).toBe(true);
    expect(store.getModel().nodes).toEqual(before.nodes);
    await append("Revised ending");
    expect(chat.revert(replies()[0]!.id)).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual(["Alpha", "Bravo", "Revised ending"]);
    const xml = store.getModel().nodes.map(node => node.sourceXml).join("");
    expect(xml.match(/<w:ins\b/g)).toHaveLength(2);
    expect(xml).not.toContain("First ending");
  });

  it("reports net changes across calls and reverts only the chosen turn", async () => {
    const { chat, store, respond, replies } = await open();
    const [first, second] = store.getModel().nodes.map(node => node.blockId!);
    respond.mockImplementationOnce(async turn => {
      const added = await call(turn, "add", "docx_edit", { ops: [
        { op: "setText", block: first, text: "First edit" },
        { op: "insertParagraphs", paragraphs: [{ text: "Temporary" }] },
      ] });
      const touched = added.structuredContent!.touched as Array<{ block: string; change: string }>;
      await call(turn, "remove", "docx_edit", { ops: [
        { op: "deleteBlock", block: touched.find(item => item.change === "created")!.block },
      ] });
    }).mockImplementationOnce(async turn => {
      await call(turn, "edit", "docx_edit", { ops: [{ op: "setText", block: second, text: "Later edit" }] });
    });
    await chat.send("First", CONFIG, APPLY);
    await chat.send("Second", CONFIG, APPLY);
    const [earlier, later] = replies();
    expect(earlier!.changes).toEqual([{ block: first, change: "changed", preview: "First edit" }]);
    expect(earlier!.turnId).not.toBe(later!.turnId);
    expect(chat.revert(earlier!.id)).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual(["Alpha", "Later edit"]);
    expect(replies().map(reply => reply.reverted)).toEqual([true, false]);
    expect(chat.revert(earlier!.id)).toBe(false);
    expect(store.undo()).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual(["First edit", "Later edit"]);
  });

  it.each([
    [{ model: "another-model" }, true],
    [{ harness: "ai-sdk" }, true],
    [{ baseURL: "http://localhost/v1" }, true],
    [{ openaiApi: "responses" }, true],
    [{ apiKey: "another-key" }, false],
  ] as const)("uses the correct conversation after a settings change (%j)", async (change, restart) => {
    const { chat, createConversation } = await open();
    await chat.send("First", CONFIG, APPLY);
    await chat.send("Second", { ...CONFIG, ...change }, APPLY);
    expect(createConversation).toHaveBeenCalledTimes(restart ? 2 : 1);
    expect(chat.getState().messages.filter(message => message.role === "note")).toHaveLength(restart ? 1 : 0);
  });

  it("recovers after a provider error and ignores empty and overlapping sends", async () => {
    const { chat, respond, replies, createConversation } = await open();
    respond.mockRejectedValueOnce(new AgentHarnessError("auth", "Key rejected", 401));
    await chat.send("  ", CONFIG, APPLY);
    const pending = chat.send("First", CONFIG, APPLY);
    await chat.send("Too soon", CONFIG, APPLY);
    await pending;
    expect(chat.getState().running).toBe(false);
    expect(replies()[0]).toMatchObject({ status: "failed", error: { kind: "auth", message: "Key rejected" } });
    await chat.send("Retry", CONFIG, APPLY);
    expect(replies()[1]!.status).toBe("done");
    expect(respond.mock.calls.map(([turn]) => turn.prompt)).toEqual(["First", "Retry"]);
    expect(createConversation).toHaveBeenCalledTimes(1);
  });

  it("keeps one review across follow-ups and moves it only when edits are added", async () => {
    const { chat, respond, store, replies } = await open();
    const mode = { ...APPLY, proposeEdits: true };
    respond.mockImplementationOnce(async turn => {
      await call(turn, "edit", "docx_edit", {
        ops: [{ op: "insertParagraphs", paragraphs: [{ text: "Pending" }] }],
      });
    });
    await chat.send("Add", CONFIG, mode);
    const proposal = replies()[0]!.proposal!;
    const block = idAt(proposal.preview, 2);
    proposal.setSelected(0, false);
    respond.mockImplementationOnce(async turn => {
      await call(turn, "read", "docx_read", {});
    });
    await chat.send("Read", CONFIG, mode);
    expect(replies().map(m => m.proposal)).toEqual([proposal, undefined]);
    respond.mockImplementationOnce(async turn => {
      await call(turn, "edit", "docx_edit", {
        ops: [{ op: "replaceText", block, find: "Pending", replace: "Revised" }],
      });
    });
    await chat.send("Revise", CONFIG, mode);
    expect(replies().map(m => m.proposal)).toEqual([undefined, undefined, proposal]);
    expect(bodyTexts(proposal.preview)).toEqual(["Alpha", "Bravo", "Revised"]);
    expect(proposal.getSnapshot().selected).toEqual([1]);
    proposal.discard();
    expect(replies().map(m => m.proposalDecision)).toEqual([undefined, undefined, "Rejected 2 edits"]);
    expect(bodyTexts(store.getModel())).toEqual(["Alpha", "Bravo"]);
    expect(store.canUndo()).toBe(false);
    await chat.send("Continue", CONFIG, mode);
    expect(respond.mock.calls[3]![0].context?.match(/Rejected 2 edits/g)).toHaveLength(1);
  });

  it.each(["reset", "load", "dispose"])("invalidates a pending proposal on %s", async action => {
    const { chat, respond, store, replies } = await open();
    respond.mockImplementationOnce(async turn => {
      await call(turn, "edit", "docx_edit", { ops: [{ op: "setText", block: idAt(store.getModel(), 0), text: "Proposed" }] });
    });
    await chat.send("Suggest an edit", CONFIG, { ...APPLY, proposeEdits: true, streamEdits: true });
    const proposal = replies()[0]!.proposal!;
    expect(proposal.getSnapshot().edits[0]).toMatchObject({ before: "Alpha", after: "Proposed" });
    expect(replies()[0]!.changes).toEqual([]);
    expect(store.canUndo()).toBe(false);
    if (action === "reset") chat.reset();
    if (action === "dispose") chat.dispose();
    if (action === "load") store.load((await loadDocx(p("Another document"))).model);
    expect(proposal.status).toBe("discarded");
    expect(proposal.accept().ok).toBe(false);
  });

  it.each(["reset", "load"])("handles conversation history on %s", async action => {
    const { store, chat, respond, reset, replies, createConversation } = await open();
    const block = idAt(store.getModel(), 0);
    respond.mockImplementationOnce(async turn => {
      await call(turn, "edit", "docx_edit", { ops: [{ op: "setText", block, text: "Edited" }] });
    });
    await chat.send("Edit", CONFIG, APPLY);
    const message = replies()[0]!;
    expect(message.changes).toHaveLength(1);
    if (action === "reset") {
      chat.reset();
      expect(chat.getState()).toEqual({ messages: [], running: false, writing: [] });
      expect(bodyTexts(store.getModel())).toEqual(["Edited", "Bravo"]);
    } else {
      store.load((await loadDocx(p("Another document"))).model);
      expect(chat.getState().messages.at(-1)?.role).toBe("note");
      expect(replies()[0]!.detached).toBe(true);
      expect(chat.revert(message.id)).toBe(false);
      expect(bodyTexts(store.getModel())).toEqual(["Another document"]);
    }
    expect(reset).toHaveBeenCalledTimes(1);
    await chat.send("Hello", CONFIG, APPLY);
    expect(createConversation).toHaveBeenCalledTimes(2);
    expect(replies().at(-1)).toMatchObject({ status: "done", detached: false });
  });
});
