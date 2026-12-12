import { captureEditor } from "./editor-fixtures";
import { describe, expect, it } from "vitest";
import {
  callAgentTool,
  createDocxSession,
  createDocxTools,
  type DocxAgentSession,
  type DocxChangeEvent,
} from "@extend-ai/react-docx-agent";
import {
  getDocxEditorStore,
  type DocxEditorController,
} from "../../packages/react-viewer/src/editor";
import type { DocxDocumentStore } from "../../packages/react-viewer/src/editor-store";
import { bodyTexts, idAt, loadDocx, p, PORTRAIT } from "./agent-fixtures";

// The agent package and the editor are written against the same store
// interface without either importing the other. These tests run the agent's
// session, proposals and tools over the store of a real editor.

interface OpenEditor {
  editor: DocxEditorController;
  store: DocxDocumentStore;
  session: DocxAgentSession;
  ids: string[];
}

async function openEditor(body: string): Promise<OpenEditor> {
  const { model } = await loadDocx(body);
  const editor = captureEditor(model);
  const store = getDocxEditorStore(editor);
  return {
    editor,
    store,
    session: createDocxSession(store),
    ids: store.getModel().nodes.map((_, index) => idAt(store.getModel(), index)),
  };
}

const THREE = p("Alpha one") + p("Bravo two") + p("Charlie three");

const microtask = (): Promise<void> => Promise.resolve();

function record(session: DocxAgentSession): DocxChangeEvent[] {
  const events: DocxChangeEvent[] = [];
  session.subscribe((event) => events.push(event));
  return events;
}

describe("agent session over the editor's store", () => {
  it("replaces a multi-paragraph selection with a paragraph break in one undo step", async () => {
    const { editor, store } = await openEditor(
      p("untouched") + p("before") + p("middle") + p("after", PORTRAIT) + p("last")
    );
    const original = store.getModel();
    const start = { kind: "paragraph", nodeIndex: 1 } as const;
    const end = { kind: "paragraph", nodeIndex: 3 } as const;
    expect(editor.splitParagraphAtSelection("before", 4, 2, start, end))
      .toEqual({ paragraphIndex: 2, caretOffset: 0 });
    const edited = store.getModel();
    expect(bodyTexts(edited)).toEqual(["untouched", "befo", "ter", "last"]);
    expect(edited.nodes[0]).toBe(original.nodes[0]);
    expect(edited.nodes[2]!.blockId).toBe(original.nodes[3]!.blockId);
    expect(edited.nodes[3]).toBe(original.nodes[4]);
    expect(edited.metadata.sections?.map(section => section.startNodeIndex)).toEqual([0, 3]);
    expect(store.undo()).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual(bodyTexts(original));
    expect(store.canUndo()).toBe(false);
    expect(store.redo()).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual(bodyTexts(edited));
  });

  it("replaces a selection within a table cell without changing adjacent cells", async () => {
    const { editor, store } = await openEditor(
      "<w:tbl><w:tr><w:tc>" + p("first") + p("middle") + p("last") +
      "</w:tc><w:tc>" + p("other") + "</w:tc></w:tr></w:tbl>"
    );
    const original = store.getModel().nodes[0]!;
    const start = { kind: "table-cell", tableIndex: 0, rowIndex: 0, cellIndex: 0, paragraphIndex: 0 } as const;
    expect(editor.splitParagraphAtSelection("first", 2, 1, start, { ...start, paragraphIndex: 2 }))
      .toEqual({ paragraphIndex: 1, caretOffset: 0 });
    const table = store.getModel().nodes[0]!;
    if (table.type !== "table" || original.type !== "table") throw Error("Expected a table");
    expect(table.rows[0]!.cells[0]!.nodes).toMatchObject([
      { children: [{ text: "fi" }] }, { children: [{ text: "ast" }] },
    ]);
    expect(table.rows[0]!.cells[1]).toBe(original.rows[0]!.cells[1]);
    expect(store.undo()).toBe(true);
    expect(store.getModel().nodes[0]).toBe(original);
  });

  it("pastes lines as paragraphs and keeps the suffix after the final caret", async () => {
    const { editor, store } = await openEditor(THREE);
    const from = { kind: "paragraph", nodeIndex: 0 } as const;
    const to = { kind: "paragraph", nodeIndex: 1 } as const;
    const before = store.getModel();
    expect(editor.splitParagraphAtSelection("Alpha one", 6, 5, from, to, ["first", "", "last"]))
      .toEqual({ paragraphIndex: 2, caretOffset: 4 });
    expect(bodyTexts(store.getModel())).toEqual(["Alpha first", "", "last two", "Charlie three"]);
    expect(store.getModel().nodes[3]).toBe(before.nodes[2]);
    expect(store.undo()).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual(bodyTexts(before));
    expect(store.canUndo()).toBe(false);
  });

  it("shares revisions and undo history between the editor and agent tools", async () => {
    const { editor, store, session, ids } = await openEditor(THREE);
    const events = record(session);
    const { tools } = createDocxTools(session);
    const read = await callAgentTool(tools, "docx_read", {});
    const blocks = read.structuredContent!.blocks as Array<{ id: string }>;

    editor.commitParagraphText(1, "User edit");
    await microtask();
    const before = store.getModel();
    const stale = session.apply([
      { op: "setText", block: ids[0]!, text: "First" },
      { op: "replaceText", block: ids[1]!, find: "Bravo two", replace: "Stale" },
    ]);
    expect(stale).toMatchObject({ ok: false, error: { index: 1, code: "text_not_found" } });
    expect(store.getModel()).toBe(before);
    for (const index of [0, 2]) {
      const result = await callAgentTool(tools, "docx_edit", {
        ops: [{ op: "setText", block: blocks[index]!.id, text: "Agent edit" }],
      }, { turnId: "turn-1" });
      expect(result.isError).toBeUndefined();
      expect(events.at(-1)).toMatchObject({
        origin: "agent", revision: store.getRevision(), touched: [ids[index]],
      });
    }
    expect(bodyTexts(store.getModel())).toEqual(["Agent edit", "User edit", "Agent edit"]);
    editor.undo();
    await microtask();
    expect(bodyTexts(store.getModel())).toEqual(["Alpha one", "User edit", "Charlie three"]);
    expect(session.redo()).toBe(true);
    expect(events.map(event => event.origin)).toEqual(["user", "agent", "agent", "undo", "redo"]);
    expect(events[0]!.touched).toEqual([ids[1]]);
    expect(events.at(-1)!.touched).toEqual([ids[0], ids[2]]);
  });

  it("holds proposed edits back until the user accepts them", async () => {
    const { editor, store, session, ids } = await openEditor(THREE);
    const agent = createDocxTools(session, { edits: "propose" });

    await callAgentTool(agent.tools, "docx_edit", {
      ops: [
        { op: "replaceText", block: ids[0], find: "one", replace: "1" },
        { op: "replaceText", block: ids[2], find: "three", replace: "3" },
      ],
    });

    // Nothing has changed for the user, who keeps typing elsewhere.
    expect(bodyTexts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo two",
      "Charlie three",
    ]);
    expect(store.canUndo()).toBe(false);
    editor.commitParagraphText(1, "Bravo, typed by the user");

    const proposal = agent.getProposal()!;
    expect(proposal.status).toBe("open");
    const accepted = proposal.accept({ label: "Accept suggestions" });

    expect(accepted.ok).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual([
      "Alpha 1",
      "Bravo, typed by the user",
      "Charlie 3",
    ]);
    // Accepting is one step on top of the user's typing.
    editor.undo();
    expect(bodyTexts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo, typed by the user",
      "Charlie three",
    ]);
  });
});
