import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  createDocxMemoryStore,
  createDocxProposal,
  createDocxReview,
  createDocxSession,
  diffDocxBlocks,
  indexDocxBlocks,
  revertDocxBlocks,
  shortDocxBlockId,
  type DocxChangeEvent,
  type DocxDocumentStore,
  type DocxStoreChange,
  type DocxStoreRange,
} from "@extend-ai/react-docx-agent";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { updateParagraphText } from "@extend-ai/react-docx-editor-ops";
import {
  LANDSCAPE,
  PORTRAIT,
  bodyTexts,
  idAt,
  loadDocx,
  p,
  reopen,
  savedBody,
  table,
  tabbed,
} from "./agent-fixtures";

const THREE = p("One") + p("Two") + p("Three");

/** A change the way the person at the keyboard makes one: not through ops. */
function typeInto(store: DocxDocumentStore, index: number, text: string) {
  return store.commit((model) => updateParagraphText(model, index, text), {
    origin: "user",
  });
}

function cellId(model: DocModel, body: number, row: number, cell: number) {
  const node = model.nodes[body]!;
  if (node.type !== "table") throw new Error("expected a table");
  return node.rows[row]!.cells[cell]!.nodes[0]!.blockId!;
}

describe("the memory store", () => {
  it("commits a change as one revision, one undo step and one event", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const changes: DocxStoreChange[] = [];
    store.subscribe((change) => changes.push(change));

    expect(store.getRevision()).toBe(0);
    expect(typeInto(store, 0, "Uno")).toBe(true);

    expect(store.getRevision()).toBe(1);
    expect(bodyTexts(store.getModel())).toEqual(["Uno", "Two", "Three"]);
    expect(changes).toHaveLength(1);
    expect(changes[0]).toMatchObject({ revision: 1, origin: "user" });
    expect(changes[0]!.previous).toBe(model);
    expect(changes[0]!.model).toBe(store.getModel());
  });

  it("does nothing when the update returns nothing or the same model", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    let heard = 0;
    store.subscribe(() => (heard += 1));

    expect(store.commit(() => undefined)).toBe(false);
    expect(store.commit((current) => current)).toBe(false);
    expect(store.getRevision()).toBe(0);
    expect(store.canUndo()).toBe(false);
    expect(heard).toBe(0);
  });

  it("does not run an update on a read-only document", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model, {
      readOnlyReason: "it is a signed copy.",
    });
    let ran = false;
    expect(
      store.commit((current) => {
        ran = true;
        return updateParagraphText(current, 0, "Uno");
      })
    ).toBe(false);
    expect(ran).toBe(false);
    expect(store.getReadOnlyReason()).toBe("it is a signed copy.");
  });

  it("undoes and redoes, and says which it was", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const origins: string[] = [];
    store.subscribe((change) => origins.push(change.origin));

    typeInto(store, 0, "Uno");
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(model);
    expect(store.canRedo()).toBe(true);
    expect(store.redo()).toBe(true);
    expect(bodyTexts(store.getModel())[0]).toBe("Uno");
    expect(store.redo()).toBe(false);
    expect(origins).toEqual(["user", "undo", "redo"]);
    expect(store.getRevision()).toBe(3);
  });

  it("puts commits that share a group into one undo step", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const commit = (index: number, text: string, group?: string) =>
      store.commit((current) => updateParagraphText(current, index, text), {
        origin: "agent",
        ...(group === undefined ? {} : { group }),
      });

    commit(0, "Uno", "turn-1");
    commit(1, "Dos", "turn-1");
    expect(store.getRevision()).toBe(2);
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(model);
    expect(store.canUndo()).toBe(false);

    // One redo brings the whole group back.
    store.redo();
    expect(bodyTexts(store.getModel())).toEqual(["Uno", "Dos", "Three"]);
  });

  it("closes a group as soon as anything else changes the document", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const agent = (index: number, text: string) =>
      store.commit((current) => updateParagraphText(current, index, text), {
        origin: "agent",
        group: "turn-1",
      });

    agent(0, "Uno");
    typeInto(store, 2, "Tres");
    agent(1, "Dos");
    store.undo();
    expect(bodyTexts(store.getModel())).toEqual(["Uno", "Two", "Tres"]);
    store.undo();
    expect(bodyTexts(store.getModel())).toEqual(["Uno", "Two", "Three"]);

    // An undo closes the group as well: what comes after it is a step of its
    // own, not part of the step underneath the one that was undone.
    const nextTurn = (index: number, text: string) =>
      store.commit((current) => updateParagraphText(current, index, text), {
        origin: "agent",
        group: "turn-2",
      });
    store.undo();
    expect(store.getModel()).toBe(model);
    agent(0, "Uno");
    nextTurn(1, "Dos");
    store.undo();
    nextTurn(2, "Tres");
    store.undo();
    expect(bodyTexts(store.getModel())).toEqual(["Uno", "Two", "Three"]);
  });

  it("leaves no undo step for a group that ends where it began", async () => {
    // As when paragraphs shown while an edit streams in are taken out again.
    const { model } = await loadDocx(THREE + p("Four", PORTRAIT) + p("Five"));
    const store = createDocxMemoryStore(model);
    const session = createDocxSession(store);
    typeInto(store, 2, "Tres");
    const base = store.getModel();

    const shown = session.apply(
      [{ op: "insertParagraphs", after: idAt(base, 0), paragraphs: [{ text: "Draft" }] }],
      { group: "turn-1" }
    );
    if (!shown.ok) throw new Error(shown.error.message);
    expect(
      session.revert(base, shown.results[0]!.created, { group: "turn-1" })
    ).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual(["One", "Two", "Tres", "Four", "Five"]);
    expect(store.getRevision()).toBe(3);

    // The one step left is the typing before the group.
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(model);
    expect(store.canUndo()).toBe(false);
    store.redo();

    // The group is closed: the same key now starts a step of its own.
    session.apply([{ op: "setText", block: idAt(base, 0), text: "Uno" }], {
      group: "turn-1",
    });
    store.undo();
    expect(bodyTexts(store.getModel())).toEqual(["One", "Two", "Tres", "Four", "Five"]);
  });

  it("forgets its history when another file is loaded", async () => {
    const first = await loadDocx(THREE);
    const second = await loadDocx(p("Other"));
    const store = createDocxMemoryStore(first.model);
    const origins: string[] = [];
    store.subscribe((change) => origins.push(change.origin));

    typeInto(store, 0, "Uno");
    store.load(second.model);
    expect(origins).toEqual(["user", "load"]);
    expect(store.canUndo()).toBe(false);
    expect(bodyTexts(store.getModel())).toEqual(["Other"]);
  });

  it("saves only when it was given a way to", async () => {
    const { model } = await loadDocx(THREE);
    expect(createDocxMemoryStore(model).getDocxBytes).toBeUndefined();
    const bytes = new ArrayBuffer(4);
    const store = createDocxMemoryStore(model, { serialize: async () => bytes });
    expect(await store.getDocxBytes!()).toBe(bytes);
  });
});

describe("a session", () => {
  it("applies edits through the store and reports exactly what it touched", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const session = createDocxSession(store);
    const events: DocxChangeEvent[] = [];
    session.subscribe((event) => events.push(event));

    const result = session.apply(
      [
        { op: "replaceText", block: "body/0", find: "One", replace: "Uno" },
        { op: "insertParagraphs", after: "body/0", paragraphs: [{ text: "New" }] },
      ],
      { label: "Translate" }
    );

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.revision).toBe(1);
    expect(bodyTexts(session.getModel())).toEqual(["Uno", "New", "Two", "Three"]);
    expect(result.touched).toEqual([idAt(model, 0), idAt(session.getModel(), 1)]);
    expect(events).toHaveLength(1);
    expect(events[0]).toMatchObject({
      revision: 1,
      origin: "agent",
      label: "Translate",
    });
    expect(events[0]!.touched).toBe(result.touched);
    expect(events[0]!.previous).toBe(model);
    expect(events[0]!.model).toBe(session.getModel());
  });

  it("leaves the document alone when an edit is refused", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const session = createDocxSession(store);
    let heard = 0;
    session.subscribe(() => (heard += 1));

    const result = session.apply([
      { op: "replaceText", block: "body/0", find: "One", replace: "Uno" },
      { op: "replaceText", block: "body/1", find: "missing", replace: "x" },
    ]);

    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error).toMatchObject({ index: 1, code: "text_not_found" });
    expect(result.revision).toBe(0);
    expect(session.getModel()).toBe(model);
    expect(store.canUndo()).toBe(false);
    expect(heard).toBe(0);
  });

  it("makes no undo step for an edit that changes nothing", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const session = createDocxSession(store);
    const result = session.apply([
      { op: "replaceText", block: "body/0", find: "One", replace: "One" },
    ]);
    expect(result).toMatchObject({ ok: true, revision: 0, touched: [] });
    expect(store.canUndo()).toBe(false);
  });

  it("refuses edits on a document that cannot be changed, and says why", async () => {
    const { model } = await loadDocx(THREE);
    const edit = [
      { op: "setText", block: "body/0", text: "Uno" } as const,
    ];

    const locked = createDocxSession(
      createDocxMemoryStore(model, { readOnlyReason: "it is a signed copy." })
    );
    const refused = locked.apply([...edit]);
    expect(refused.ok).toBe(false);
    if (refused.ok) return;
    expect(refused.error.code).toBe("read_only");
    expect(refused.error.message).toContain("it is a signed copy.");

    const store = createDocxMemoryStore(model);
    const reader = createDocxSession(store, { readOnly: true });
    expect(reader.apply([...edit])).toMatchObject({
      ok: false,
      error: { code: "read_only" },
    });
    expect(reader.revert(model, [idAt(model, 0)])).toBe(false);
    // The same store still takes edits from a session that may write.
    expect(createDocxSession(store).apply([...edit]).ok).toBe(true);
  });

  it("undoes a whole turn at once", async () => {
    const { model } = await loadDocx(THREE);
    const session = createDocxSession(createDocxMemoryStore(model));
    session.apply(
      [{ op: "replaceText", block: "body/0", find: "One", replace: "Uno" }],
      { group: "turn-7" }
    );
    session.apply([{ op: "deleteBlock", block: "body/2" }], { group: "turn-7" });
    expect(bodyTexts(session.getModel())).toEqual(["Uno", "Two"]);

    expect(session.undo()).toBe(true);
    expect(session.getModel()).toBe(model);
    expect(session.undo()).toBe(false);
    expect(session.redo()).toBe(true);
    expect(bodyTexts(session.getModel())).toEqual(["Uno", "Two"]);
  });

  it("works out what the user touched by comparing", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const session = createDocxSession(store);
    const events: DocxChangeEvent[] = [];
    session.subscribe((event) => events.push(event));

    typeInto(store, 1, "Dos");
    store.commit((current) => ({
      ...current,
      nodes: current.nodes.filter((_, at) => at !== 2),
    }));
    store.undo();

    expect(events.map((event) => event.origin)).toEqual(["user", "user", "undo"]);
    expect(events[0]!.touched).toEqual([idAt(model, 1)]);
    expect(events[1]!.touched).toEqual([idAt(model, 2)]);
    expect(events[2]!.touched).toEqual([idAt(model, 2)]);
  });

  it("shares a store with other sessions", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const writer = createDocxSession(store);
    const watcher = createDocxSession(store);
    const heard: number[] = [];
    const stop = watcher.subscribe((event) => heard.push(event.revision));

    writer.apply([{ op: "setText", block: "body/0", text: "Uno" }]);
    expect(heard).toEqual([1]);
    expect(watcher.getRevision()).toBe(1);

    stop();
    writer.apply([{ op: "setText", block: "body/0", text: "Eins" }]);
    expect(heard).toEqual([1]);
  });
});

describe("a session with a viewer", () => {
  async function withView(body: string) {
    const { model } = await loadDocx(body);
    const calls: Array<[string, DocxStoreRange]> = [];
    let context: ReturnType<
      NonNullable<DocxDocumentStore["view"]>["getContext"]
    > = { visibleBlocks: [] };
    const store: DocxDocumentStore = {
      ...createDocxMemoryStore(model),
      view: {
        reveal: (target) => (calls.push(["reveal", target]), true),
        select: (target) => (calls.push(["select", target]), true),
        getContext: () => context,
      },
    };
    return {
      model,
      calls,
      session: createDocxSession(store),
      show: (next: typeof context) => (context = next),
    };
  }

  it("has no view when the store has none", async () => {
    const { model } = await loadDocx(THREE);
    expect(createDocxSession(createDocxMemoryStore(model)).view).toBeUndefined();
  });

  it("turns a quote into the offsets the viewer takes", async () => {
    const { model, session, calls } = await withView(
      p("The cat saw the other cat") + p("Two")
    );
    const view = session.view!;

    expect(view.reveal({ block: "body/1" })).toBe(true);
    expect(view.select({ block: "body/0", find: "saw" })).toBe(true);
    expect(view.select({ block: "body/0", find: "cat", occurrence: 2 })).toBe(true);
    expect(calls).toEqual([
      ["reveal", { block: idAt(model, 1) }],
      ["select", { block: idAt(model, 0), start: 8, end: 11 }],
      ["select", { block: idAt(model, 0), start: 22, end: 25 }],
    ]);

    // Nothing is shown for a quote that is not there, or not there once.
    expect(view.reveal({ block: "body/0", find: "dog" })).toBe(false);
    expect(view.reveal({ block: "body/0", find: "cat" })).toBe(false);
    expect(view.reveal({ block: "body/9" })).toBe(false);
    expect(calls).toHaveLength(3);
  });

  it("describes the selection the way an edit names text", async () => {
    const { model, session, show } = await withView(
      p("The cat saw the other cat") + p("Two") + p("Three")
    );
    const [first, second, third] = [0, 1, 2].map((at) => idAt(model, at));
    const view = session.view!;

    expect(view.getContext()).toEqual({ visibleBlocks: [] });

    show({
      visibleBlocks: [first!, second!],
      selection: {
        start: { block: first!, offset: 4 },
        end: { block: first!, offset: 4 },
      },
    });
    expect(view.getContext()).toEqual({
      visibleBlocks: [first, second],
      selection: [{ block: first }],
    });

    show({
      visibleBlocks: [],
      selection: {
        start: { block: first!, offset: 22 },
        end: { block: first!, offset: 25 },
      },
    });
    const repeated = view.getContext().selection!;
    expect(repeated).toEqual([{ block: first, find: "cat", occurrence: 2 }]);
    // What comes back is a target an edit accepts as it is.
    expect(
      session.apply([{ op: "replaceText", ...repeated[0]!, find: "cat", replace: "dog" }]).ok
    ).toBe(true);
    session.undo();

    // A selection that runs across paragraphs, dragged from the end backwards.
    show({
      visibleBlocks: [],
      selection: {
        start: { block: third!, offset: 2 },
        end: { block: first!, offset: 12 },
      },
    });
    expect(view.getContext().selection).toEqual([
      { block: first, find: "the other cat" },
      { block: second, find: "Two" },
      { block: third, find: "Th" },
    ]);
  });
});

describe("comparing two versions of a document", () => {
  it("finds nothing in a copy, however it was made", async () => {
    const { model } = await loadDocx(THREE + table([["A1", "B1"]]) + p("Last"));
    expect(diffDocxBlocks(model, structuredClone(model))).toEqual({
      changed: [],
      created: [],
      removed: [],
    });
  });

  it("reports a change in a table on the paragraph that changed", async () => {
    const { model } = await loadDocx(table([["A1", "B1"]]) + p("Last"));
    const cell = cellId(model, 0, 0, 1);
    const edited = applyDocxOps(model, [
      { op: "replaceText", block: cell, find: "B1", replace: "B one" },
      { op: "insertParagraphs", paragraphs: [{ text: "Added" }] },
      { op: "deleteBlock", block: "body/1" },
    ]);
    expect(edited.ok).toBe(true);
    if (!edited.ok) return;
    expect(diffDocxBlocks(model, edited.model)).toEqual({
      changed: [cell],
      created: [idAt(edited.model, 1)],
      removed: [idAt(model, 1)],
    });
  });

  it("notices a change of style where the text is the same", async () => {
    const { model } = await loadDocx(THREE);
    const styled = applyDocxOps(model, [
      { op: "setParagraphStyle", block: "body/1", align: "center" },
    ]);
    expect(styled.ok).toBe(true);
    if (!styled.ok) return;
    expect(diffDocxBlocks(model, styled.model).changed).toEqual([idAt(model, 1)]);

    const again = applyDocxOps(styled.model, [
      { op: "setParagraphStyle", block: "body/1", align: "right" },
    ]);
    expect(again.ok).toBe(true);
    if (!again.ok) return;
    expect(diffDocxBlocks(styled.model, again.model).changed).toEqual([
      idAt(model, 1),
    ]);
  });
});

describe("putting blocks back", () => {
  it("undoes one edit out of several and keeps what came after", async () => {
    const { model, pkg } = await loadDocx(THREE);
    const original = await savedBody(model, pkg);
    const store = createDocxMemoryStore(model);
    const session = createDocxSession(store);

    session.apply([
      { op: "replaceText", block: "body/0", find: "One", replace: "Uno" },
      { op: "replaceText", block: "body/1", find: "Two", replace: "Dos" },
    ]);
    typeInto(store, 2, "Three, typed later");

    expect(session.revert(model, [idAt(model, 0)])).toBe(true);
    expect(bodyTexts(session.getModel())).toEqual([
      "One",
      "Dos",
      "Three, typed later",
    ]);
    // The block is its earlier self, so it is saved exactly as it was.
    expect(session.getModel().nodes[0]).toBe(model.nodes[0]);

    // Putting it back is itself one step that can be undone.
    session.undo();
    expect(bodyTexts(session.getModel())[0]).toBe("Uno");
    session.redo();

    expect(session.revert(model, [idAt(model, 1), idAt(model, 2)])).toBe(true);
    expect(await savedBody(session.getModel(), pkg)).toBe(original);
    expect(session.revert(model, [idAt(model, 1)])).toBe(false);
  });

  it("takes out what was added and puts back what was removed", async () => {
    const { model } = await loadDocx(
      p("A") + p("B", PORTRAIT) + p("C") + p("D"),
      { sectionProperties: LANDSCAPE }
    );
    const starts = (current: DocModel) =>
      current.metadata.sections?.map((section) => section.startNodeIndex);
    expect(starts(model)).toEqual([0, 2]);

    const edited = applyDocxOps(model, [
      { op: "insertParagraphs", after: "body/0", paragraphs: [{ text: "New" }] },
      { op: "deleteBlock", block: "body/2" },
    ]);
    expect(edited.ok).toBe(true);
    if (!edited.ok) return;
    expect(bodyTexts(edited.model)).toEqual(["A", "New", "B", "D"]);
    expect(starts(edited.model)).toEqual([0, 3]);
    const added = idAt(edited.model, 1);

    const withoutNew = revertDocxBlocks(edited.model, model, [added]);
    expect(bodyTexts(withoutNew)).toEqual(["A", "B", "D"]);
    expect(starts(withoutNew)).toEqual([0, 2]);

    const withC = revertDocxBlocks(edited.model, model, [idAt(model, 2)]);
    expect(bodyTexts(withC)).toEqual(["A", "New", "B", "C", "D"]);
    expect(starts(withC)).toEqual([0, 3]);

    const both = revertDocxBlocks(edited.model, model, [added, idAt(model, 2)]);
    expect(bodyTexts(both)).toEqual(["A", "B", "C", "D"]);
    expect(starts(both)).toEqual([0, 2]);

    // An id neither version knows changes nothing.
    expect(revertDocxBlocks(edited.model, model, ["nope"])).toBe(edited.model);
  });

  it("puts back one cell and leaves the rest of the table as it is", async () => {
    const { model, pkg } = await loadDocx(
      table([["A1", "B1"], ["A2", "B2"]]) + p("Last")
    );
    const original = await savedBody(model, pkg);
    const a1 = cellId(model, 0, 0, 0);
    const b2 = cellId(model, 0, 1, 1);
    const edited = applyDocxOps(model, [
      { op: "replaceText", block: a1, find: "A1", replace: "A one" },
      { op: "replaceText", block: b2, find: "B2", replace: "B two" },
    ]);
    expect(edited.ok).toBe(true);
    if (!edited.ok) return;
    expect(edited.rewritten).toEqual([]);

    const reverted = revertDocxBlocks(edited.model, model, [a1]);
    expect(diffDocxBlocks(model, reverted).changed).toEqual([b2]);
    const body = await savedBody(reverted, pkg);
    expect(body).toContain("<w:t>A1</w:t>");
    expect(body).not.toContain("A one");
    expect(body).toContain("B two");

    const all = revertDocxBlocks(reverted, model, [b2]);
    expect(await savedBody(all, pkg)).toBe(original);
  });

  it("puts back one cell whose text was changed inside the table's markup", async () => {
    // A cell with a tab cannot be patched when the file is saved: its text is
    // changed inside its markup, and the table's markup with it.
    const { model, pkg } = await loadDocx(
      table([["A1", tabbed("B1")], ["A2", "B2"]]) + p("Last")
    );
    const original = await savedBody(model, pkg);
    const a1 = cellId(model, 0, 0, 0);
    const b1 = cellId(model, 0, 0, 1);
    const edited = applyDocxOps(model, [
      { op: "replaceText", block: a1, find: "A1", replace: "A one" },
      { op: "replaceText", block: b1, find: "B1", replace: "B one" },
    ]);
    expect(edited.ok).toBe(true);
    if (!edited.ok) return;
    expect(edited.rewritten).toEqual([]);

    const withoutB = revertDocxBlocks(edited.model, model, [b1]);
    expect(diffDocxBlocks(model, withoutB).changed).toEqual([a1]);
    let body = await savedBody(withoutB, pkg);
    expect(body).toContain("A one");
    expect(body).toContain("<w:t>B1</w:t><w:tab/><w:t>x</w:t>");
    expect(body).not.toContain("B one");

    const withoutA = revertDocxBlocks(edited.model, model, [a1]);
    expect(diffDocxBlocks(model, withoutA).changed).toEqual([b1]);
    body = await savedBody(withoutA, pkg);
    expect(body).toContain("<w:t>A1</w:t>");
    expect(body).toContain("<w:t>B one</w:t><w:tab/><w:t>x</w:t>");
    expect(body).not.toContain("A one");

    // One after the other, in either order, gives the file back as it was.
    expect(
      await savedBody(revertDocxBlocks(withoutB, model, [a1]), pkg)
    ).toBe(original);
    expect(
      await savedBody(revertDocxBlocks(withoutA, model, [b1]), pkg)
    ).toBe(original);
  });

  it("puts back one cell of a table that had to be rewritten", async () => {
    // Two cells that read exactly the same: the table's markup cannot say
    // which of them changed, so the table is written out afresh.
    const { model, pkg } = await loadDocx(
      table([[tabbed("B1"), tabbed("B1")], ["A2", "B2"]]) + p("Last")
    );
    const a2 = cellId(model, 0, 1, 0);
    const b1 = cellId(model, 0, 0, 1);
    const edited = applyDocxOps(model, [
      { op: "replaceText", block: a2, find: "A2", replace: "A two" },
      { op: "replaceText", block: b1, find: "B1", replace: "B one" },
    ]);
    expect(edited.ok).toBe(true);
    if (!edited.ok) return;
    expect(edited.rewritten).toContain(idAt(model, 0));

    const reverted = revertDocxBlocks(edited.model, model, [b1]);
    expect(diffDocxBlocks(model, reverted).changed).toEqual([a2]);
    const body = await savedBody(reverted, pkg);
    expect(body).toContain("A two");
    expect(body).not.toContain("B one");
    expect(body.split("<w:t>B1</w:t><w:tab/><w:t>x</w:t>")).toHaveLength(3);
  });
});

describe("reviewing the assistant's edits", () => {
  async function reviewing(body = THREE) {
    const loaded = await loadDocx(body);
    const store = createDocxMemoryStore(loaded.model);
    const session = createDocxSession(store);
    const review = createDocxReview(session);
    let notified = 0;
    review.subscribe(() => (notified += 1));
    return { ...loaded, store, session, review, notified: () => notified };
  }

  it("lists what the assistant changed, added and removed", async () => {
    const { model, store, session, review, notified } = await reviewing();
    typeInto(store, 2, "Three!");
    expect(review.pending).toEqual([]);

    session.apply([
      { op: "replaceText", block: "body/0", find: "One", replace: "Uno" },
      { op: "insertParagraphs", after: "body/0", paragraphs: [{ text: "New" }] },
      { op: "deleteBlock", block: "body/1" },
    ]);

    expect(review.pending).toEqual([
      { block: idAt(model, 0), change: "changed", before: "One", after: "Uno" },
      { block: idAt(session.getModel(), 1), change: "created", after: "New" },
      { block: idAt(model, 1), change: "removed", before: "Two" },
    ]);
    expect(notified()).toBe(1);
  });

  it("keeps some and discards others", async () => {
    const { model, pkg, session, review } = await reviewing();
    const original = await savedBody(model, pkg);
    session.apply([
      { op: "replaceText", block: "body/0", find: "One", replace: "Uno" },
      { op: "replaceText", block: "body/1", find: "Two", replace: "Dos" },
      { op: "replaceText", block: "body/2", find: "Three", replace: "Tres" },
    ]);

    review.keep([idAt(model, 0)]);
    expect(review.pending.map((item) => item.after)).toEqual(["Dos", "Tres"]);

    expect(review.discard([idAt(model, 1)])).toBe(true);
    expect(bodyTexts(session.getModel())).toEqual(["Uno", "Two", "Tres"]);
    expect(review.pending.map((item) => item.after)).toEqual(["Tres"]);

    expect(review.discard()).toBe(true);
    expect(review.pending).toEqual([]);
    expect(bodyTexts(session.getModel())).toEqual(["Uno", "Two", "Three"]);

    // Each discard is one undo step; the kept edit is still the first step.
    session.undo();
    session.undo();
    expect(bodyTexts(session.getModel())).toEqual(["Uno", "Dos", "Tres"]);
    session.undo();
    expect(await savedBody(session.getModel(), pkg)).toBe(original);
  });

  it("discards everything in one undo step", async () => {
    const { model, session, review } = await reviewing();
    session.apply(
      [{ op: "replaceText", block: "body/0", find: "One", replace: "Uno" }],
      { group: "turn-1" }
    );
    session.apply(
      [{ op: "insertParagraphs", paragraphs: [{ text: "End" }] }],
      { group: "turn-2" }
    );
    expect(review.pending).toHaveLength(2);

    expect(review.discard()).toBe(true);
    expect(bodyTexts(session.getModel())).toEqual(["One", "Two", "Three"]);
    session.undo();
    expect(bodyTexts(session.getModel())).toEqual(["Uno", "Two", "Three", "End"]);
    expect(model.nodes).toHaveLength(3);
  });

  it("follows undo and redo", async () => {
    const { store, session, review } = await reviewing();
    session.apply([
      { op: "replaceText", block: "body/0", find: "One", replace: "Uno" },
    ]);
    session.undo();
    expect(review.pending).toEqual([]);
    session.redo();
    expect(review.pending).toHaveLength(1);

    // Undone and then overtaken by another change: it cannot come back.
    session.undo();
    typeInto(store, 1, "Dos");
    expect(session.redo()).toBe(false);
    expect(review.pending).toEqual([]);
    typeInto(store, 0, "Typed by the user");
    expect(review.pending).toEqual([]);
  });

  it("goes back only as far as what the user kept", async () => {
    const { model, session, review } = await reviewing();
    const first = idAt(model, 0);
    session.apply([
      { op: "replaceText", block: first, find: "One", replace: "Uno" },
    ]);
    review.keep();
    session.apply([
      { op: "replaceText", block: first, find: "Uno", replace: "Eins" },
    ]);
    expect(review.pending).toEqual([
      { block: first, change: "changed", before: "Uno", after: "Eins" },
    ]);

    review.discard();
    expect(bodyTexts(session.getModel())[0]).toBe("Uno");
  });

  it("reviews table cells one at a time", async () => {
    const { model, session, review } = await reviewing(
      table([["A1", "B1"]]) + p("Last")
    );
    const a1 = cellId(model, 0, 0, 0);
    const b1 = cellId(model, 0, 0, 1);
    session.apply([
      { op: "replaceText", block: a1, find: "A1", replace: "A one" },
      { op: "replaceText", block: b1, find: "B1", replace: "B one" },
    ]);
    expect(review.pending.map((item) => item.block)).toEqual([a1, b1]);

    review.discard([a1]);
    expect(review.pending).toEqual([
      { block: b1, change: "changed", before: "B1", after: "B one" },
    ]);
    expect(diffDocxBlocks(model, session.getModel()).changed).toEqual([b1]);
  });

  it("starts over when another file is loaded, and stops when closed", async () => {
    const { store, session, review, notified } = await reviewing();
    session.apply([{ op: "setText", block: "body/0", text: "Uno" }]);
    expect(review.pending).toHaveLength(1);

    store.load((await loadDocx(p("Other"))).model);
    expect(review.pending).toEqual([]);

    review.close();
    const heard = notified();
    session.apply([{ op: "setText", block: "body/0", text: "Otro" }]);
    expect(review.pending).toEqual([]);
    expect(notified()).toBe(heard);
  });
});

describe("proposed edits", () => {
  it("change nothing until they are accepted", async () => {
    const { model } = await loadDocx(THREE);
    const session = createDocxSession(createDocxMemoryStore(model));
    const proposal = createDocxProposal(session);

    const added = proposal.add([
      { op: "replaceText", block: "body/0", find: "One", replace: "Uno" },
      { op: "insertParagraphs", after: "body/0", paragraphs: [{ text: "New" }] },
    ]);
    expect(added.ok).toBe(true);
    expect(session.getModel()).toBe(model);
    expect(bodyTexts(proposal.preview)).toEqual(["Uno", "New", "Two", "Three"]);
    expect(proposal.status).toBe("open");

    // A later edit can name a block an earlier one proposed to add.
    const created = idAt(proposal.preview, 1);
    expect(
      proposal.add([{ op: "setText", block: created, text: "Newer" }]).ok
    ).toBe(true);

    const accepted = proposal.accept({ label: "Accept suggestions" });
    expect(accepted.ok).toBe(true);
    expect(proposal.status).toBe("accepted");
    expect(bodyTexts(session.getModel())).toEqual([
      "Uno",
      "Newer",
      "Two",
      "Three",
    ]);
    expect(idAt(session.getModel(), 1)).toBe(created);

    // Accepting is one undo step, and can only happen once.
    session.undo();
    expect(session.getModel()).toBe(model);
    expect(proposal.accept().ok).toBe(false);
  });

  it("keep what the user typed elsewhere in the meantime", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const session = createDocxSession(store);
    const proposal = createDocxProposal(session);
    proposal.add([
      { op: "replaceText", block: "body/0", find: "One", replace: "Uno" },
    ]);

    typeInto(store, 2, "Three, typed");
    expect(proposal.refresh().ok).toBe(true);
    expect(bodyTexts(proposal.preview)).toEqual(["Uno", "Two", "Three, typed"]);
    expect(proposal.accept().ok).toBe(true);
    expect(bodyTexts(session.getModel())).toEqual(["Uno", "Two", "Three, typed"]);
  });

  it("fail cleanly when the text they quote has changed", async () => {
    const { model } = await loadDocx(THREE);
    const store = createDocxMemoryStore(model);
    const session = createDocxSession(store);
    const proposal = createDocxProposal(session);
    proposal.add([
      { op: "replaceText", block: "body/1", find: "Two", replace: "Dos" },
      { op: "replaceText", block: "body/0", find: "One", replace: "Uno" },
    ]);

    typeInto(store, 0, "Changed by the user");
    const before = session.getModel();
    const accepted = proposal.accept();
    expect(accepted.ok).toBe(false);
    if (accepted.ok) return;
    expect(accepted.error).toMatchObject({ index: 1, code: "text_not_found" });
    expect(session.getModel()).toBe(before);
    expect(proposal.status).toBe("open");

    const refreshed = proposal.refresh();
    expect(refreshed.ok).toBe(false);
    if (refreshed.ok) return;
    expect(refreshed.error.message).toContain("no longer fit");

    // The part that still fits can be accepted on its own.
    expect(proposal.accept({ only: [0] }).ok).toBe(true);
    expect(bodyTexts(session.getModel())).toEqual([
      "Changed by the user",
      "Dos",
      "Three",
    ]);
  });

  it("can be dropped", async () => {
    const { model } = await loadDocx(THREE);
    const session = createDocxSession(createDocxMemoryStore(model));
    const proposal = createDocxProposal(session);
    proposal.add([{ op: "deleteBlock", block: "body/0" }]);
    proposal.discard();
    expect(proposal.status).toBe("discarded");
    expect(proposal.add([{ op: "deleteBlock", block: "body/1" }]).ok).toBe(false);
    expect(proposal.accept().ok).toBe(false);
    expect(session.getModel()).toBe(model);
  });
});

describe("ids from another copy of the file", () => {
  it("are refused instead of naming whatever sits there now", async () => {
    const { model, pkg } = await loadDocx(THREE);
    const index = indexDocxBlocks(model);
    const shortTwo = shortDocxBlockId(index, idAt(model, 1));
    expect(shortTwo).toBe(`${index.tag}/1`);
    expect(index.tag).toMatch(/^[0-9a-f]{3}$/);

    // In this copy the short id works, also for a block added since.
    const edited = applyDocxOps(model, [
      { op: "insertParagraphs", before: shortTwo, paragraphs: [{ text: "New" }] },
    ]);
    expect(edited.ok).toBe(true);
    if (!edited.ok) return;
    const editedIndex = indexDocxBlocks(edited.model);
    const shortNew = shortDocxBlockId(editedIndex, idAt(edited.model, 1));
    expect(shortNew.startsWith(`${index.tag}/`)).toBe(true);
    expect(
      applyDocxOps(edited.model, [{ op: "deleteBlock", block: shortNew }]).ok
    ).toBe(true);
    expect(shortDocxBlockId(editedIndex, idAt(model, 1))).toBe(shortTwo);

    // Saved and opened again, "Two" has moved down one place. The old id for
    // it must not delete "New", which is what now sits at place 1.
    const later = await reopen(edited.model, pkg);
    expect(bodyTexts(later.model)).toEqual(["One", "New", "Two", "Three"]);
    expect(indexDocxBlocks(later.model).tag).not.toBe(index.tag);
    for (const stale of [shortTwo, shortNew]) {
      const result = applyDocxOps(later.model, [
        { op: "deleteBlock", block: stale },
      ]);
      expect(result.ok).toBe(false);
      if (result.ok) return;
      expect(result.error.code).toBe("block_not_found");
      expect(result.error.message).toContain("earlier copy");
    }
  });
});
