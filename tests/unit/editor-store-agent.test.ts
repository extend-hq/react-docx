import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import {
  callAgentTool,
  createDocxSession,
  createDocxTools,
  type DocxAgentSession,
  type DocxChangeEvent,
} from "@extend-ai/react-docx-agent";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import {
  getDocxEditorStore,
  useDocxEditor,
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
  let editor: DocxEditorController | undefined;
  renderToStaticMarkup(
    React.createElement(function EditorProbe(): null {
      editor = useDocxEditor({ starterModel: model });
      return null;
    })
  );
  const store = getDocxEditorStore(editor!);
  return {
    editor: editor!,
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

const texts = (model: DocModel): string[] => bodyTexts(model);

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
    expect(texts(edited)).toEqual(["untouched", "befo", "ter", "last"]);
    expect(edited.nodes[0]).toBe(original.nodes[0]);
    expect(edited.nodes[2]!.blockId).toBe(original.nodes[3]!.blockId);
    expect(edited.nodes[3]).toBe(original.nodes[4]);
    expect(edited.metadata.sections?.map(section => section.startNodeIndex)).toEqual([0, 3]);
    expect(store.undo()).toBe(true);
    expect(texts(store.getModel())).toEqual(texts(original));
    expect(store.canUndo()).toBe(false);
    expect(store.redo()).toBe(true);
    expect(texts(store.getModel())).toEqual(texts(edited));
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
    expect(texts(store.getModel())).toEqual(["Alpha first", "", "last two", "Charlie three"]);
    expect(store.getModel().nodes[3]).toBe(before.nodes[2]);
    expect(store.undo()).toBe(true);
    expect(texts(store.getModel())).toEqual(texts(before));
    expect(store.canUndo()).toBe(false);
  });

  it("edits the document the editor has open", async () => {
    const { store, session, ids } = await openEditor(THREE);

    const result = session.apply([
      { op: "replaceText", block: ids[1]!, find: "two", replace: "2" },
    ]);

    expect(result).toMatchObject({ ok: true, touched: [ids[1]] });
    expect(result.revision).toBe(store.getRevision());
    expect(texts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo 2",
      "Charlie three",
    ]);
  });

  it("applies a batch as a whole or not at all", async () => {
    const { store, session, ids } = await openEditor(THREE);

    const result = session.apply([
      { op: "replaceText", block: ids[0]!, find: "one", replace: "1" },
      { op: "replaceText", block: ids[1]!, find: "missing", replace: "x" },
    ]);

    expect(result).toMatchObject({
      ok: false,
      error: { index: 1, code: "text_not_found" },
    });
    expect(texts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo two",
      "Charlie three",
    ]);
    expect(store.getRevision()).toBe(0);
    expect(store.canUndo()).toBe(false);
  });

  it("takes back a whole turn with one undo, whoever asks for it", async () => {
    const { editor, store, session, ids } = await openEditor(THREE);
    const turn = { group: "turn-1" };

    session.apply(
      [{ op: "replaceText", block: ids[0]!, find: "one", replace: "1" }],
      turn
    );
    session.apply(
      [
        { op: "insertParagraphs", after: ids[0]!, paragraphs: [{ text: "New" }] },
        { op: "setText", block: ids[2]!, text: "Charlie 3" },
      ],
      turn
    );
    expect(texts(store.getModel())).toEqual([
      "Alpha 1",
      "New",
      "Bravo two",
      "Charlie 3",
    ]);

    // The user pressing undo in the editor.
    editor.undo();
    expect(texts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo two",
      "Charlie three",
    ]);
    expect(store.canUndo()).toBe(false);

    expect(session.redo()).toBe(true);
    expect(texts(store.getModel())).toEqual([
      "Alpha 1",
      "New",
      "Bravo two",
      "Charlie 3",
    ]);
    expect(session.undo()).toBe(true);
    expect(texts(store.getModel())[0]).toBe("Alpha one");
  });

  it("keeps the user's own undo steps apart from the assistant's turn", async () => {
    const { editor, store, session, ids } = await openEditor(THREE);

    editor.commitParagraphText(1, "Bravo, typed by the user");
    session.apply(
      [{ op: "replaceText", block: ids[0]!, find: "one", replace: "1" }],
      { group: "turn-1" }
    );
    session.apply(
      [{ op: "replaceText", block: ids[2]!, find: "three", replace: "3" }],
      { group: "turn-1" }
    );

    session.undo();
    expect(texts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo, typed by the user",
      "Charlie three",
    ]);
    session.undo();
    expect(texts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo two",
      "Charlie three",
    ]);
  });

  it("refuses an edit whose quote the user has since typed over", async () => {
    const { editor, store, session, ids } = await openEditor(THREE);

    // The assistant read "Bravo two"; then the user changed it.
    editor.commitParagraphText(1, "Bravo second");
    const revision = store.getRevision();
    const result = session.apply([
      { op: "replaceText", block: ids[1]!, find: "two", replace: "2" },
    ]);

    expect(result).toMatchObject({
      ok: false,
      error: { code: "text_not_found" },
    });
    expect(texts(store.getModel())[1]).toBe("Bravo second");
    expect(store.getRevision()).toBe(revision);
  });

  it("lets edits elsewhere land while the user is typing in another paragraph", async () => {
    const { editor, store, session, ids } = await openEditor(THREE);

    editor.commitParagraphText(1, "Bravo two and more");
    const result = session.apply([
      { op: "replaceText", block: ids[2]!, find: "three", replace: "3" },
    ]);
    editor.commitParagraphText(1, "Bravo two and more, still typing");

    expect(result.ok).toBe(true);
    expect(texts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo two and more, still typing",
      "Charlie 3",
    ]);
  });

  it("tells listeners about its own edits before apply returns", async () => {
    const { session, ids } = await openEditor(THREE);
    const events = record(session);

    const result = session.apply(
      [
        { op: "replaceText", block: ids[0]!, find: "one", replace: "1" },
        { op: "deleteBlock", block: ids[2]! },
      ],
      { label: "Tidy up" }
    );

    expect(events).toHaveLength(1);
    expect(events[0]).toMatchObject({
      origin: "agent",
      label: "Tidy up",
      revision: result.revision,
    });
    expect([...events[0]!.touched].sort()).toEqual([ids[0], ids[2]].sort());
  });

  it("tells listeners what the user's own typing touched", async () => {
    const { editor, session, ids } = await openEditor(THREE);
    const events = record(session);

    editor.commitParagraphText(1, "Bravo, typed by the user");
    await microtask();

    expect(events.map((event) => event.origin)).toEqual(["user"]);
    expect(events[0]!.touched).toEqual([ids[1]]);
  });

  it("tells listeners about undo and redo, and what they put back", async () => {
    const { editor, session, ids } = await openEditor(THREE);
    session.apply([
      { op: "replaceText", block: ids[0]!, find: "one", replace: "1" },
    ]);
    const events = record(session);

    editor.undo();
    await microtask();
    session.redo();

    expect(events.map((event) => event.origin)).toEqual(["undo", "redo"]);
    expect(events[0]!.touched).toEqual([ids[0]]);
    expect(events[1]!.touched).toEqual([ids[0]]);
  });

  it("puts one block back and keeps the rest of the turn", async () => {
    const { store, session, ids } = await openEditor(THREE);
    const before = session.getModel();
    session.apply(
      [
        { op: "replaceText", block: ids[0]!, find: "one", replace: "1" },
        { op: "replaceText", block: ids[2]!, find: "three", replace: "3" },
      ],
      { group: "turn-1" }
    );

    expect(session.revert(before, [ids[2]!])).toBe(true);

    expect(texts(store.getModel())).toEqual([
      "Alpha 1",
      "Bravo two",
      "Charlie three",
    ]);
    // Discarding is its own step: undoing it brings the edit back.
    session.undo();
    expect(texts(store.getModel())[2]).toBe("Charlie 3");
  });

  it("refuses everything for a session opened for reading only", async () => {
    const { store, ids } = await openEditor(THREE);
    const readOnly = createDocxSession(store, { readOnly: true });

    const result = readOnly.apply([
      { op: "setText", block: ids[0]!, text: "Changed" },
    ]);

    expect(result).toMatchObject({ ok: false, error: { code: "read_only" } });
    expect(texts(store.getModel())[0]).toBe("Alpha one");
  });

  it("shares one document between sessions on the same editor", async () => {
    const { store, session, ids } = await openEditor(THREE);
    const second = createDocxSession(store);
    const seenBySecond = record(second);

    session.apply([
      { op: "replaceText", block: ids[0]!, find: "one", replace: "1" },
    ]);

    expect(texts(second.getModel())[0]).toBe("Alpha 1");
    expect(seenBySecond).toHaveLength(1);
    expect(seenBySecond[0]!.touched).toEqual([ids[0]]);
  });
});

describe("agent tools over the editor's store", () => {
  it("reads the open document and edits it by the ids it read", async () => {
    const { store, session } = await openEditor(THREE);
    const { tools } = createDocxTools(session);

    const read = await callAgentTool(tools, "docx_read", {});
    const shown = read.content[0]!.text;
    expect(shown).toContain("Bravo two");
    const id = /\[([^\]\s]+)[^\]]*\] Bravo two/.exec(shown)?.[1];
    expect(id).toBeDefined();

    const edit = await callAgentTool(
      tools,
      "docx_edit",
      { ops: [{ op: "replaceText", block: id, find: "two", replace: "2" }] },
      { turnId: "turn-1" }
    );

    expect(edit.isError).toBeFalsy();
    expect(texts(store.getModel())[1]).toBe("Bravo 2");
  });

  it("makes one undo step of the calls of one turn", async () => {
    const { editor, store, session, ids } = await openEditor(THREE);
    const { tools } = createDocxTools(session);
    const turn = { turnId: "turn-1" };

    await callAgentTool(
      tools,
      "docx_edit",
      { ops: [{ op: "replaceText", block: ids[0], find: "one", replace: "1" }] },
      turn
    );
    await callAgentTool(
      tools,
      "docx_edit",
      { ops: [{ op: "replaceText", block: ids[2], find: "three", replace: "3" }] },
      turn
    );
    expect(texts(store.getModel())).toEqual([
      "Alpha 1",
      "Bravo two",
      "Charlie 3",
    ]);

    editor.undo();

    expect(texts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo two",
      "Charlie three",
    ]);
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
    expect(texts(store.getModel())).toEqual([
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
    expect(texts(store.getModel())).toEqual([
      "Alpha 1",
      "Bravo, typed by the user",
      "Charlie 3",
    ]);
    // Accepting is one step on top of the user's typing.
    editor.undo();
    expect(texts(store.getModel())).toEqual([
      "Alpha one",
      "Bravo, typed by the user",
      "Charlie three",
    ]);
  });
});
