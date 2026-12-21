import { captureEditor } from "./editor-fixtures";
import { describe, expect, it } from "vitest";
import type {
  DocModel,
  ParagraphNode,
  TableNode,
} from "@extend-ai/react-docx-doc-model";
import {
  getDocxEditorStore,
  type DocxEditorSelection,
  type DocxTextRange,
} from "../../packages/react-viewer/src/editor";
import {
  createDocxStoreChangeHub,
  createDocxProjectionHost,
  remapDocxCursor,
  shiftOffsetThroughTextChange,
  type DocxDocumentStore,
  type DocxStoreChange,
} from "../../packages/react-viewer/src/editor-store";

function paragraph(blockId: string, text: string): ParagraphNode {
  return { type: "paragraph", blockId, children: [{ type: "text", text }] };
}

function table(blockId: string, cells: ParagraphNode[][]): TableNode {
  return {
    type: "table",
    blockId,
    rows: cells.map((row) => ({
      type: "table-row",
      cells: row.map((cell) => ({ type: "table-cell", nodes: [cell] })),
    })),
  };
}

function model(nodes: DocModel["nodes"]): DocModel {
  return {
    nodes,
    metadata: {
      sourceParts: 1,
      warnings: [],
      headerSections: [],
      footerSections: [],
      paragraphStyles: [],
      defaultParagraphStyleId: "Normal",
    },
  };
}

const textOf = (node: ParagraphNode): string =>
  node.children
    .map((child) => (child.type === "text" ? child.text : ""))
    .join("");

const texts = (document: DocModel): string[] =>
  document.nodes.map((node) =>
    node.type === "paragraph" ? textOf(node) : "[table]"
  );

function withNodes(document: DocModel, nodes: DocModel["nodes"]): DocModel {
  return { ...document, nodes };
}

function caret(nodeIndex: number, offset: number): DocxTextRange {
  return {
    start: { location: { kind: "paragraph", nodeIndex }, offset },
    end: { location: { kind: "paragraph", nodeIndex }, offset },
  };
}

describe("shiftOffsetThroughTextChange", () => {
  it("keeps offsets ahead of the change and moves those behind it", () => {
    const before = "The quick brown fox";
    const after = "The very quick brown fox";
    expect(shiftOffsetThroughTextChange(before, after, 2)).toBe(2);
    expect(shiftOffsetThroughTextChange(before, after, 4)).toBe(4);
    expect(shiftOffsetThroughTextChange(before, after, 10)).toBe(15);
    expect(shiftOffsetThroughTextChange(before, after, before.length)).toBe(
      after.length
    );
  });

  it("sends an offset inside replaced text to the end of the replacement", () => {
    // "quick" (4..9) becomes "slow".
    expect(
      shiftOffsetThroughTextChange("The quick fox", "The slow fox", 6)
    ).toBe(8);
  });

  it("follows deletions", () => {
    expect(shiftOffsetThroughTextChange("abcdef", "abef", 5)).toBe(3);
    expect(shiftOffsetThroughTextChange("abcdef", "abef", 3)).toBe(2);
    expect(shiftOffsetThroughTextChange("abcdef", "", 4)).toBe(0);
  });

  it("returns the offset untouched when the text did not change", () => {
    expect(shiftOffsetThroughTextChange("same", "same", 3)).toBe(3);
  });
});

describe("remapDocxCursor", () => {
  const selectionAt = (nodeIndex: number): DocxEditorSelection => ({
    kind: "paragraph",
    nodeIndex,
  });

  it("returns the same cursor when nothing it points at moved", () => {
    const previous = model([paragraph("a", "one"), paragraph("b", "two")]);
    const next = withNodes(previous, [
      previous.nodes[0]!,
      paragraph("b", "two!"),
    ]);
    const cursor = { selection: selectionAt(0), activeTextRange: caret(0, 2) };

    expect(remapDocxCursor(previous, next, cursor, textOf)).toBe(cursor);
  });

  it("follows the caret's block when blocks are inserted above it", () => {
    const previous = model([paragraph("a", "one"), paragraph("b", "two")]);
    const next = withNodes(previous, [
      previous.nodes[0]!,
      paragraph("new-1", "inserted"),
      paragraph("new-2", "inserted"),
      previous.nodes[1]!,
    ]);

    const moved = remapDocxCursor(
      previous,
      next,
      { selection: selectionAt(1), activeTextRange: caret(1, 2) },
      textOf
    );

    expect(moved.selection).toEqual(selectionAt(3));
    expect(moved.activeTextRange).toEqual(caret(3, 2));
  });

  it("follows the caret's block when blocks above it are removed", () => {
    const previous = model([
      paragraph("a", "one"),
      paragraph("b", "two"),
      paragraph("c", "three"),
    ]);
    const next = withNodes(previous, [previous.nodes[2]!]);

    const moved = remapDocxCursor(
      previous,
      next,
      { selection: selectionAt(2), activeTextRange: caret(2, 4) },
      textOf
    );

    expect(moved.activeTextRange).toEqual(caret(0, 4));
  });

  it("moves the caret with the text when its own paragraph is edited", () => {
    const previous = model([paragraph("a", "The quick brown fox")]);
    const next = withNodes(previous, [
      paragraph("a", "The very quick brown fox"),
    ]);

    const moved = remapDocxCursor(
      previous,
      next,
      { selection: selectionAt(0), activeTextRange: caret(0, 19) },
      textOf
    );

    expect(moved.activeTextRange).toEqual(caret(0, 24));
  });

  it("keeps both ends of a selection that spans paragraphs", () => {
    const previous = model([
      paragraph("a", "one"),
      paragraph("b", "two"),
      paragraph("c", "three"),
    ]);
    const next = withNodes(previous, [
      paragraph("new", "inserted"),
      ...previous.nodes,
    ]);
    const range: DocxTextRange = {
      start: { location: { kind: "paragraph", nodeIndex: 0 }, offset: 1 },
      end: { location: { kind: "paragraph", nodeIndex: 2 }, offset: 3 },
    };

    const moved = remapDocxCursor(
      previous,
      next,
      { selection: selectionAt(0), activeTextRange: range },
      textOf
    );

    expect(moved.activeTextRange).toEqual({
      start: { location: { kind: "paragraph", nodeIndex: 1 }, offset: 1 },
      end: { location: { kind: "paragraph", nodeIndex: 3 }, offset: 3 },
    });
    expect(moved.selection).toEqual(selectionAt(1));
  });

  it("goes to the next block left when the caret's block is removed", () => {
    const previous = model([
      paragraph("a", "one"),
      paragraph("b", "two"),
      paragraph("c", "three"),
    ]);
    const next = withNodes(previous, [
      paragraph("new", "inserted"),
      previous.nodes[0]!,
      previous.nodes[2]!,
    ]);

    const moved = remapDocxCursor(
      previous,
      next,
      { selection: selectionAt(1), activeTextRange: caret(1, 2) },
      textOf
    );

    // "c" followed the removed block and is now third.
    expect(moved.activeTextRange).toEqual(caret(2, 0));
  });

  it("goes to the end of the block before when nothing follows", () => {
    const previous = model([paragraph("a", "one"), paragraph("b", "two")]);
    const next = withNodes(previous, [previous.nodes[0]!]);

    const moved = remapDocxCursor(
      previous,
      next,
      { selection: selectionAt(1), activeTextRange: caret(1, 1) },
      textOf
    );

    expect(moved.activeTextRange).toEqual(caret(0, 3));
  });

  it("follows a caret inside a table cell when the table moves", () => {
    const grid = table("t", [
      [paragraph("c00", "left"), paragraph("c01", "right")],
    ]);
    const previous = model([paragraph("a", "one"), grid]);
    const next = withNodes(previous, [
      paragraph("new", "inserted"),
      previous.nodes[0]!,
      grid,
    ]);
    const inCell: DocxTextRange = {
      start: {
        location: {
          kind: "table-cell",
          tableIndex: 1,
          rowIndex: 0,
          cellIndex: 1,
          paragraphIndex: 0,
        },
        offset: 2,
      },
      end: {
        location: {
          kind: "table-cell",
          tableIndex: 1,
          rowIndex: 0,
          cellIndex: 1,
          paragraphIndex: 0,
        },
        offset: 2,
      },
    };

    const moved = remapDocxCursor(
      previous,
      next,
      {
        selection: {
          kind: "table-cell",
          tableIndex: 1,
          rowIndex: 0,
          cellIndex: 1,
        },
        activeTextRange: inCell,
      },
      textOf
    );

    expect(moved.selection).toEqual({
      kind: "table-cell",
      tableIndex: 2,
      rowIndex: 0,
      cellIndex: 1,
    });
    expect(moved.activeTextRange?.start.location).toMatchObject({
      kind: "table-cell",
      tableIndex: 2,
      cellIndex: 1,
    });
    expect(moved.activeTextRange?.start.offset).toBe(2);
  });

  it("remaps a selection that has no text range", () => {
    const previous = model([paragraph("a", "one"), paragraph("b", "two")]);
    const next = withNodes(previous, [
      paragraph("new", "inserted"),
      ...previous.nodes,
    ]);

    expect(
      remapDocxCursor(previous, next, { selection: selectionAt(1) }, textOf)
    ).toEqual({ selection: selectionAt(2) });
  });
});

describe("store change hub", () => {
  const change = (revision: number): DocxStoreChange => {
    const empty = model([]);
    return { revision, origin: "user", previous: empty, model: empty };
  };

  it("delivers nothing until flushed, then in order", () => {
    const hub = createDocxStoreChangeHub();
    const seen: number[] = [];
    hub.subscribe((event) => seen.push(event.revision));

    hub.push(change(1));
    hub.push(change(2));
    expect(seen).toEqual([]);

    hub.flush();
    expect(seen).toEqual([1, 2]);
  });

  it("delivers a change made by a listener after the one being delivered", () => {
    const hub = createDocxStoreChangeHub();
    const order: string[] = [];
    hub.subscribe((event) => {
      order.push(`first sees ${event.revision}`);
      if (event.revision === 1) {
        hub.push(change(2));
        hub.flush();
      }
    });
    hub.subscribe((event) => order.push(`second sees ${event.revision}`));

    hub.push(change(1));
    hub.flush();

    expect(order).toEqual([
      "first sees 1",
      "second sees 1",
      "first sees 2",
      "second sees 2",
    ]);
  });

  it("keeps delivering when a listener throws", async () => {
    const hub = createDocxStoreChangeHub();
    const seen: number[] = [];
    const rethrown: unknown[] = [];
    const onError = (error: unknown): void => {
      rethrown.push(error);
    };
    process.on("uncaughtException", onError);
    try {
      hub.subscribe(() => {
        throw new Error("listener failed");
      });
      hub.subscribe((event) => seen.push(event.revision));

      hub.push(change(1));
      hub.flush();
      expect(seen).toEqual([1]);

      await new Promise((resolve) => setTimeout(resolve, 0));
      expect(rethrown).toHaveLength(1);
    } finally {
      process.off("uncaughtException", onError);
    }
  });

  it("drops changes nobody is listening for", () => {
    const hub = createDocxStoreChangeHub();
    hub.push(change(1));
    const seen: number[] = [];
    hub.subscribe((event) => seen.push(event.revision));
    hub.flush();
    expect(seen).toEqual([]);
  });
});

function threeParagraphs(): DocModel {
  return model([
    paragraph("a", "Alpha"),
    paragraph("b", "Bravo"),
    paragraph("c", "Charlie"),
  ]);
}

/** Replaces the text of one paragraph, leaving every other node as it was. */
const setText =
  (blockId: string, text: string) =>
  (current: DocModel): DocModel =>
    withNodes(
      current,
      current.nodes.map((node) =>
        node.blockId === blockId ? paragraph(blockId, text) : node
      )
    );

const insertBefore =
  (blockId: string, added: ParagraphNode) =>
  (current: DocModel): DocModel =>
    withNodes(
      current,
      current.nodes.flatMap((node) =>
        node.blockId === blockId ? [added, node] : [node]
      )
    );

function record(store: DocxDocumentStore): DocxStoreChange[] {
  const changes: DocxStoreChange[] = [];
  store.subscribe((change) => changes.push(change));
  return changes;
}

const microtask = (): Promise<void> => Promise.resolve();

describe("editor document store", () => {
  it("is one object that always acts on the current document", () => {
    const editor = captureEditor(threeParagraphs());
    const store = getDocxEditorStore(editor);

    expect(getDocxEditorStore(editor)).toBe(store);
    expect(store.getRevision()).toBe(0);

    expect(store.commit(setText("a", "Alpha one"))).toBe(true);
    expect(store.commit(setText("a", "Alpha two"))).toBe(true);

    // The controller from the first render still holds the first model; the
    // store does not.
    expect(texts(editor.model)[0]).toBe("Alpha");
    expect(texts(store.getModel())[0]).toBe("Alpha two");
    expect(store.getRevision()).toBe(2);
  });

  it("commits nothing when the update returns nothing or the same model", () => {
    const store = getDocxEditorStore(captureEditor(threeParagraphs()));
    const changes = record(store);

    expect(store.commit(() => undefined)).toBe(false);
    expect(store.commit((current) => current)).toBe(false);

    expect(store.getRevision()).toBe(0);
    expect(store.canUndo()).toBe(false);
    expect(changes).toEqual([]);
  });

  it("reports each commit to listeners before it returns", () => {
    const store = getDocxEditorStore(captureEditor(threeParagraphs()));
    const changes = record(store);
    const before = store.getModel();

    store.commit(setText("b", "Bravo!"), {
      origin: "external",
      label: "Tightened wording",
    });

    expect(changes).toHaveLength(1);
    expect(changes[0]).toMatchObject({
      revision: 1,
      origin: "external",
      label: "Tightened wording",
    });
    expect(changes[0]!.previous).toBe(before);
    expect(changes[0]!.model).toBe(store.getModel());
  });

  it("treats a commit as the user's unless told otherwise", () => {
    const store = getDocxEditorStore(captureEditor(threeParagraphs()));
    const changes = record(store);

    store.commit(setText("b", "Bravo!"));

    expect(changes[0]!.origin).toBe("user");
  });

  it("undoes a whole group in one step", () => {
    const store = getDocxEditorStore(captureEditor(threeParagraphs()));

    store.commit(setText("a", "A1"), { origin: "external", group: "turn-1" });
    store.commit(setText("b", "B1"), { origin: "external", group: "turn-1" });
    store.commit(setText("c", "C1"), { origin: "external", group: "turn-1" });
    expect(texts(store.getModel())).toEqual(["A1", "B1", "C1"]);

    expect(store.undo()).toBe(true);
    expect(texts(store.getModel())).toEqual(["Alpha", "Bravo", "Charlie"]);
    expect(store.canUndo()).toBe(false);

    expect(store.redo()).toBe(true);
    expect(texts(store.getModel())).toEqual(["A1", "B1", "C1"]);
  });

  it("keeps separate groups, and ungrouped commits, as separate steps", () => {
    const store = getDocxEditorStore(captureEditor(threeParagraphs()));

    store.commit(setText("a", "A1"), { group: "turn-1" });
    store.commit(setText("b", "B1"), { group: "turn-2" });
    store.commit(setText("c", "C1"));

    store.undo();
    expect(texts(store.getModel())).toEqual(["A1", "B1", "Charlie"]);
    store.undo();
    expect(texts(store.getModel())).toEqual(["A1", "Bravo", "Charlie"]);
    store.undo();
    expect(texts(store.getModel())).toEqual(["Alpha", "Bravo", "Charlie"]);
    expect(store.undo()).toBe(false);
  });

  it("ends a group when the user edits in between", () => {
    const editor = captureEditor(threeParagraphs());
    const store = getDocxEditorStore(editor);

    store.commit(setText("a", "A1"), { origin: "external", group: "turn-1" });
    editor.commitParagraphText(1, "Typed by the user");
    store.commit(setText("c", "C1"), { origin: "external", group: "turn-1" });

    store.undo();
    expect(texts(store.getModel())).toEqual([
      "A1",
      "Typed by the user",
      "Charlie",
    ]);
    store.undo();
    expect(texts(store.getModel())).toEqual(["A1", "Bravo", "Charlie"]);
    store.undo();
    expect(texts(store.getModel())).toEqual(["Alpha", "Bravo", "Charlie"]);
  });

  it("reports the user's own edits, undo and redo with their origin", async () => {
    const editor = captureEditor(threeParagraphs());
    const store = getDocxEditorStore(editor);
    const changes = record(store);

    editor.commitParagraphText(0, "Typed");
    expect(changes).toEqual([]);
    await microtask();
    expect(changes.map((change) => change.origin)).toEqual(["user"]);
    expect(texts(changes[0]!.model)[0]).toBe("Typed");

    editor.undo();
    editor.redo();
    await microtask();
    expect(changes.map((change) => change.origin)).toEqual([
      "user",
      "undo",
      "redo",
    ]);
    expect(changes.map((change) => change.revision)).toEqual([1, 2, 3]);
    expect(store.getRevision()).toBe(3);
  });

  it("reports a new document as a load and forgets the history", async () => {
    const editor = captureEditor(threeParagraphs());
    const store = getDocxEditorStore(editor);
    store.commit(setText("a", "A1"));
    const changes = record(store);

    editor.newDocument();
    await microtask();

    expect(changes.map((change) => change.origin)).toEqual(["load"]);
    expect(texts(store.getModel())).toEqual(["Alpha", "Bravo", "Charlie"]);
    expect(store.canUndo()).toBe(false);
  });

  it("keeps the user's caret on its text when blocks are added above it", () => {
    const editor = captureEditor(threeParagraphs());
    const store = getDocxEditorStore(editor);
    editor.setActiveTextRange(caret(2, 3));

    store.commit(insertBefore("a", paragraph("new", "Inserted")), {
      origin: "external",
    });

    // The caret was three characters into "Charlie"; it still is, although
    // that paragraph is now fourth instead of third.
    expect(store.view.getContext().selection).toEqual({
      start: { block: "c", offset: 3 },
      end: { block: "c", offset: 3 },
    });
  });

  it("moves the user's caret with the text when its paragraph is edited", () => {
    const editor = captureEditor(threeParagraphs());
    const store = getDocxEditorStore(editor);
    editor.setActiveTextRange(caret(2, 7));

    store.commit(setText("c", "Hey Charlie"), { origin: "external" });

    expect(store.view.getContext().selection).toEqual({
      start: { block: "c", offset: 11 },
      end: { block: "c", offset: 11 },
    });
  });

  it("puts the caret back where it was when a turn is undone", () => {
    const editor = captureEditor(threeParagraphs());
    const store = getDocxEditorStore(editor);
    editor.setActiveTextRange(caret(1, 2));

    store.commit(insertBefore("a", paragraph("new", "Inserted")), {
      origin: "external",
      group: "turn-1",
    });
    store.commit(setText("c", "C1"), { origin: "external", group: "turn-1" });
    expect(store.view.getContext().selection?.start).toEqual({
      block: "b",
      offset: 2,
    });

    store.undo();

    expect(texts(store.getModel())).toEqual(["Alpha", "Bravo", "Charlie"]);
    expect(store.view.getContext().selection).toEqual({
      start: { block: "b", offset: 2 },
      end: { block: "b", offset: 2 },
    });
  });

  it("gives blocks that arrive without an id one of their own", () => {
    const store = getDocxEditorStore(captureEditor(threeParagraphs()));

    store.commit((current) =>
      withNodes(current, [
        ...current.nodes,
        { type: "paragraph", children: [{ type: "text", text: "No id" }] },
      ])
    );

    const ids = store.getModel().nodes.map((node) => node.blockId);
    expect(ids.every((id) => typeof id === "string" && id.length > 0)).toBe(
      true
    );
    expect(new Set(ids).size).toBe(ids.length);
  });

  it("lets a listener commit without reordering what others see", () => {
    const store = getDocxEditorStore(captureEditor(threeParagraphs()));
    const seen: string[] = [];
    let replied = false;
    store.subscribe((change) => {
      seen.push(`one:${change.revision}`);
      if (!replied) {
        replied = true;
        store.commit(setText("c", "Reply"));
      }
    });
    store.subscribe((change) => seen.push(`two:${change.revision}`));

    store.commit(setText("a", "A1"));

    expect(seen).toEqual(["one:1", "two:1", "one:2", "two:2"]);
    expect(texts(store.getModel())).toEqual(["A1", "Bravo", "Reply"]);
  });

  it("has no view to act on until a viewer is mounted", () => {
    const store = getDocxEditorStore(captureEditor(threeParagraphs()));

    expect(store.view.reveal({ block: "a" })).toBe(false);
    expect(store.view.select({ block: "a" })).toBe(false);
    expect(store.view.getContext().visibleBlocks).toEqual([]);
  });

  it("reports the caret by block id and offset", () => {
    const editor = captureEditor(threeParagraphs());
    const store = getDocxEditorStore(editor);
    editor.setActiveTextRange({
      start: { location: { kind: "paragraph", nodeIndex: 1 }, offset: 1 },
      end: { location: { kind: "paragraph", nodeIndex: 2 }, offset: 4 },
    });

    expect(store.view.getContext().selection).toEqual({
      start: { block: "b", offset: 1 },
      end: { block: "c", offset: 4 },
    });
  });
});

describe("document projections", () => {
  it("separates preview and export and detaches cleanly", () => {
    const host = createDocxProjectionHost();
    const source = model([]);
    const displayed = model([paragraph("a", "Preview")]);
    const saved = model([paragraph("b", "Export")]);
    const versions: number[] = [];
    const unsubscribe = host.subscribe(() => versions.push(host.version()));
    let changed: (() => void) | undefined;
    const detach = host.attach({
      subscribe(listener) {
        changed = listener;
        return () => { changed = undefined; };
      },
      clear: () => changed?.(),
      preview: () => displayed,
      project: () => saved,
    });
    expect(host.preview?.(source)).toBe(displayed);
    expect(host.project(source)).toBe(saved);
    host.clear();
    detach();
    detach();
    expect(changed).toBeUndefined();
    expect(host.project(source)).toBe(source);
    expect(host.preview?.(source)).toBe(source);
    expect(versions).toEqual([1, 2, 3]);
    unsubscribe();
  });
});
