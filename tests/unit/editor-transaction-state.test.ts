import { describe, expect, it } from "vitest";
import {
  EDITOR_HISTORY_LIMIT,
  createTransactionalEditorStateReducer,
  type TransactionalEditorState,
} from "../../packages/react-viewer/src/editor-transaction-state";

interface TestModel {
  id: number;
  maxOffset: number;
}

interface TestSelection {
  offset: number;
}

interface TestRange {
  start: number;
  end: number;
}

interface TestPendingStyle {
  bold?: boolean;
}

type TestState = TransactionalEditorState<
  TestModel,
  TestSelection,
  TestRange,
  TestPendingStyle
>;

const clamp = (value: number, max: number): number =>
  Math.max(0, Math.min(max, value));

const reduce = createTransactionalEditorStateReducer<
  TestModel,
  TestSelection,
  TestRange,
  TestPendingStyle
>({
  cloneSelection: (selection) => ({ ...selection }),
  cloneTextRange: (range) => (range ? { ...range } : undefined),
  clonePendingStyle: (style) => (style ? { ...style } : undefined),
  sameSelection: (a, b) => a.offset === b.offset,
  sameTextRange: (a, b) =>
    a === b || (a?.start === b?.start && a?.end === b?.end),
  samePendingStyle: (a, b) => a?.bold === b?.bold,
  sameDocument: (a, b) => a.id === b.id && a.maxOffset === b.maxOffset,
  normalizeCursor: (model, selection, activeTextRange) => ({
    selection: {
      offset: clamp(selection.offset, model.maxOffset),
    },
    activeTextRange: activeTextRange
      ? {
          start: clamp(
            Math.min(activeTextRange.start, activeTextRange.end),
            model.maxOffset
          ),
          end: clamp(
            Math.max(activeTextRange.start, activeTextRange.end),
            model.maxOffset
          ),
        }
      : undefined,
  }),
});

function state(id = 0, maxOffset = 10): TestState {
  return {
    model: { id, maxOffset },
    selection: { offset: 1 },
    activeTextRange: { start: 1, end: 1 },
    pendingRunStyle: undefined,
    history: {
      past: [],
      future: [],
    },
  };
}

describe("transactional editor state", () => {
  it("commits the model, normalized cursor, pending style, and history together", () => {
    const previous = state();
    const next = reduce(previous, {
      type: "commit",
      patch: {
        model: { id: 1, maxOffset: 4 },
        selection: { offset: 99 },
        activeTextRange: { start: 8, end: 3 },
        pendingRunStyle: { bold: true },
      },
    });

    expect(next).toEqual({
      model: { id: 1, maxOffset: 4 },
      selection: { offset: 4 },
      activeTextRange: { start: 3, end: 4 },
      pendingRunStyle: { bold: true },
      history: {
        past: [
          {
            model: previous.model,
            selection: { offset: 1 },
            activeTextRange: { start: 1, end: 1 },
          },
        ],
        future: [],
      },
    });
    expect(previous.model.id).toBe(0);
    expect(previous.history.past).toHaveLength(0);
  });

  it("suppresses history pushes while invalidating a stale redo branch", () => {
    const previous = state();
    const futureSnapshot = {
      model: { id: 9, maxOffset: 10 },
      selection: { offset: 2 },
      activeTextRange: { start: 2, end: 2 },
    };
    previous.history.future = [futureSnapshot];

    const next = reduce(previous, {
      type: "commit",
      patch: { model: { id: 1, maxOffset: 10 } },
      pushHistory: false,
    });

    expect(next.model.id).toBe(1);
    expect(next.history.past).toBe(previous.history.past);
    expect(next.history.future).toEqual([]);
  });

  it("keeps the redo branch for cursor-only commits", () => {
    const previous = state();
    const futureSnapshot = {
      model: { id: 9, maxOffset: 10 },
      selection: { offset: 2 },
      activeTextRange: { start: 2, end: 2 },
    };
    previous.history.future = [futureSnapshot];

    const next = reduce(previous, {
      type: "commit",
      patch: { selection: { offset: 4 } },
      pushHistory: false,
    });

    expect(next.selection.offset).toBe(4);
    expect(next.history).toBe(previous.history);
    expect(next.history.future).toEqual([futureSnapshot]);
  });

  it("restores normalized cursors on undo and redo and clears pending style", () => {
    const initial = state();
    const edited = reduce(initial, {
      type: "commit",
      patch: {
        model: { id: 1, maxOffset: 3 },
        selection: { offset: 3 },
        activeTextRange: { start: 2, end: 3 },
        pendingRunStyle: { bold: true },
      },
    });

    const undone = reduce(edited, { type: "undo" });
    expect(undone.model.id).toBe(0);
    expect(undone.selection).toEqual({ offset: 1 });
    expect(undone.activeTextRange).toEqual({ start: 1, end: 1 });
    expect(undone.pendingRunStyle).toBeUndefined();
    expect(undone.history.future[0]).toMatchObject({
      model: edited.model,
      selection: { offset: 3 },
      activeTextRange: { start: 2, end: 3 },
    });

    const redone = reduce(undone, { type: "redo" });
    expect(redone.model.id).toBe(1);
    expect(redone.selection).toEqual({ offset: 3 });
    expect(redone.activeTextRange).toEqual({ start: 2, end: 3 });
    expect(redone.pendingRunStyle).toBeUndefined();
  });

  it("clears the redo branch after a new recorded model commit", () => {
    const edited = reduce(state(), {
      type: "commit",
      patch: { model: { id: 1, maxOffset: 10 } },
    });
    const undone = reduce(edited, { type: "undo" });
    expect(undone.history.future).toHaveLength(1);

    const branched = reduce(undone, {
      type: "commit",
      patch: { model: { id: 2, maxOffset: 10 } },
    });
    expect(branched.history.future).toHaveLength(0);
    expect(branched.history.past).toHaveLength(1);
    expect(branched.history.past[0]?.model.id).toBe(0);
  });

  it("bounds recorded history to the latest 100 snapshots", () => {
    let current = state();
    for (let id = 1; id <= EDITOR_HISTORY_LIMIT + 5; id += 1) {
      current = reduce(current, {
        type: "commit",
        patch: { model: { id, maxOffset: 10 } },
      });
    }

    expect(current.history.past).toHaveLength(EDITOR_HISTORY_LIMIT);
    expect(current.history.past[0]?.model.id).toBe(5);
    expect(current.history.past.at(-1)?.model.id).toBe(104);
  });

  describe("history groups", () => {
    const commit = (
      current: TestState,
      id: number,
      historyGroup?: string,
      pushHistory?: boolean
    ): TestState =>
      reduce(current, {
        type: "commit",
        patch: { model: { id, maxOffset: 10 } },
        historyGroup,
        pushHistory,
      });

    it("collapses commits that share a group key into one undo step", () => {
      const initial = state();
      let current = commit(initial, 1, "turn-1");
      current = commit(current, 2, "turn-1");
      current = commit(current, 3, "turn-1");

      expect(current.model.id).toBe(3);
      expect(current.history.past).toHaveLength(1);

      const undone = reduce(current, { type: "undo" });
      expect(undone.model.id).toBe(0);
      expect(undone.selection).toEqual(initial.selection);

      const redone = reduce(undone, { type: "redo" });
      expect(redone.model.id).toBe(3);
    });

    it("keeps a group open across cursor-only commits", () => {
      let current = commit(state(), 1, "turn-1");
      current = reduce(current, {
        type: "commit",
        patch: { selection: { offset: 5 } },
      });
      current = commit(current, 2, "turn-1");

      expect(current.history.past).toHaveLength(1);
      expect(reduce(current, { type: "undo" }).model.id).toBe(0);
    });

    it("starts a new step for a different key or for no key", () => {
      let current = commit(state(), 1, "turn-1");
      current = commit(current, 2, "turn-2");
      current = commit(current, 3);
      current = commit(current, 4);

      expect(current.history.past.map((entry) => entry.model.id)).toEqual([
        0, 1, 2, 3,
      ]);
    });

    it("closes a group when anything else changes the model", () => {
      let current = commit(state(), 1, "turn-1");
      current = commit(current, 2);
      current = commit(current, 3, "turn-1");

      // Three steps: the first half of the turn, the other edit, the rest.
      expect(current.history.past.map((entry) => entry.model.id)).toEqual([
        0, 1, 2,
      ]);
    });

    it("closes a group when typing is coalesced into the step before it", () => {
      let current = commit(state(), 1, "turn-1");
      current = commit(current, 2, undefined, false);
      current = commit(current, 3, "turn-1");

      expect(current.history.past.map((entry) => entry.model.id)).toEqual([
        0, 2,
      ]);
    });

    it("closes a group on undo, redo and a history reset", () => {
      const grouped = commit(state(), 1, "turn-1");

      const afterUndo = commit(reduce(grouped, { type: "undo" }), 2, "turn-1");
      expect(afterUndo.history.past.map((entry) => entry.model.id)).toEqual([
        0,
      ]);
      expect(reduce(afterUndo, { type: "undo" }).model.id).toBe(0);

      const redone = reduce(reduce(grouped, { type: "undo" }), {
        type: "redo",
      });
      const afterRedo = commit(redone, 2, "turn-1");
      expect(afterRedo.history.past.map((entry) => entry.model.id)).toEqual([
        0, 1,
      ]);

      const reset = reduce(grouped, {
        type: "replace-history",
        history: { past: [], future: [] },
      });
      const afterReset = commit(reset, 2, "turn-1");
      expect(afterReset.history.past.map((entry) => entry.model.id)).toEqual([
        1,
      ]);
    });

    it("does not let a group key leak onto a commit that skips history", () => {
      let current = commit(state(), 1, "turn-1", false);
      current = commit(current, 2, "turn-1");

      // The first commit recorded nothing to return to, so the second must.
      expect(current.history.past.map((entry) => entry.model.id)).toEqual([1]);
    });

    it("leaves no step for a group that ends where it began", () => {
      // Something is written into the document piece by piece, then taken
      // out again: there is nothing for undo to go back to.
      let current = commit(state(), 5);
      current = commit(current, 6, "turn-1");
      current = commit(current, 7, "turn-1");
      expect(current.history.past.map((entry) => entry.model.id)).toEqual([
        0, 5,
      ]);
      current = commit(current, 5, "turn-1");

      expect(current.model.id).toBe(5);
      expect(current.history.past.map((entry) => entry.model.id)).toEqual([0]);
      expect(current.history.future).toEqual([]);
      expect(reduce(current, { type: "undo" }).model.id).toBe(0);

      // The turn goes on: what it does next is a step of its own again.
      current = commit(current, 8, "turn-1");
      current = commit(current, 9, "turn-1");
      expect(current.history.past.map((entry) => entry.model.id)).toEqual([
        0, 5,
      ]);
      expect(reduce(current, { type: "undo" }).model.id).toBe(5);
    });

    it("keeps the step of an edit that is undone by hand, outside a group", () => {
      let current = commit(state(), 1);
      current = commit(current, 0);
      expect(current.history.past.map((entry) => entry.model.id)).toEqual([
        0, 1,
      ]);

      // Nor does one group swallow the step of another.
      current = commit(state(), 1, "turn-1");
      current = commit(current, 0, "turn-2");
      expect(current.history.past.map((entry) => entry.model.id)).toEqual([
        0, 1,
      ]);
    });
  });
});
