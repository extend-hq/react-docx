import { captureEditor } from "./editor-fixtures";
import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  callAgentTool,
  createDocxMemoryStore,
  createDocxSession,
  createDocxTools,
  indexDocxBlocks,
  shortDocxBlockId,
  type AgentToolResult,
  type DocxDocumentStore,
  type DocxSessionOptions,
} from "@extend-ai/react-docx-agent";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { createLiveEdits } from "../../packages/agent/src/live-edit";
import type { AgentToolCall } from "../../apps/playground/src/agent/types";
import { getDocxEditorStore } from "../../packages/react-viewer/src/editor";
import { bodyTexts, idAt, loadDocx, p } from "./agent-fixtures";

const BODY =
  p("Alpha one") + p("Bravo two") + p("Charlie three") + p("Delta four");
const ORIGINAL = ["Alpha one", "Bravo two", "Charlie three", "Delta four"];

interface Opened {
  store: DocxDocumentStore & { canUndo(): boolean };
  live: ReturnType<typeof createLiveEdits>;
  /** Flushes waiting to run, as the timer would run them. */
  waiting: Array<() => void>;
  texts(): string[];
  /** The id a model would be shown for the body block at `index`. */
  short(index: number): string;
  /** Runs the edit tool with no preview, for comparison. */
  plain(input: unknown, turnId: string): Promise<AgentToolResult>;
}

function follow(
  store: Opened["store"],
  sessionOptions: DocxSessionOptions = {}
): Opened {
  const session = createDocxSession(store, sessionOptions);
  const kit = createDocxTools(session);
  const waiting: Array<() => void> = [];
  const live = createLiveEdits({
    store,
    session,
    tools: kit.tools,
    now: () => 0,
    schedule: (run) => {
      waiting.push(run);
      return () => {
        const at = waiting.indexOf(run);
        if (at >= 0) {
          waiting.splice(at, 1);
        }
      };
    },
  });
  return {
    store,
    live,
    waiting,
    texts: () => bodyTexts(store.getModel()),
    short: (index) =>
      shortDocxBlockId(
        indexDocxBlocks(store.getModel()),
        idAt(store.getModel(), index)
      ),
    plain: (input, turnId) =>
      callAgentTool(kit.tools, "docx_edit", input, { turnId }),
  };
}

async function open(
  body = BODY,
  sessionOptions: DocxSessionOptions = {}
): Promise<Opened> {
  const { model } = await loadDocx(body);
  return follow(createDocxMemoryStore(model), sessionOptions);
}

/** The same, over the store of a real editor and its undo history. */
async function openEditor(body = BODY): Promise<Opened> {
  const { model } = await loadDocx(body);
  const editor = captureEditor(model);
  return follow(getDocxEditorStore(editor));
}

/**
 * Sends a tool call's input the way a model writes it: a few characters at a
 * time, with the document brought up to date after every piece.
 */
function stream(
  opened: Opened,
  id: string,
  turnId: string,
  input: unknown,
  options: { size?: number; upTo?: number; onPiece?: (sent: string) => void } = {}
): void {
  const text = typeof input === "string" ? input : JSON.stringify(input);
  const end = options.upTo ?? text.length;
  const size = options.size ?? 7;
  opened.live.handle({ type: "tool-start", id, name: "docx_edit" }, turnId);
  for (let at = 0; at < end; at += size) {
    const to = Math.min(at + size, end);
    opened.live.handle(
      { type: "tool-input-delta", id, delta: text.slice(at, to) },
      turnId
    );
    opened.live.flush();
    options.onPiece?.(text.slice(0, to));
  }
}

/** Runs a call whose input has all arrived, as a harness does. */
async function finish(
  opened: Opened,
  id: string,
  turnId: string,
  input: unknown
): Promise<AgentToolResult> {
  opened.live.handle({ type: "tool-input", id, input }, turnId);
  const call: AgentToolCall = { turnId, toolCallId: id };
  const result = await callAgentTool(opened.live.tools, "docx_edit", input, call);
  opened.live.handle({ type: "tool-result", id, result }, turnId);
  return result;
}

/** Everything about the body except which ids its blocks were given. */
function shape(model: DocModel): unknown {
  return JSON.parse(
    JSON.stringify(model.nodes, (key, value: unknown) =>
      key === "blockId" ? undefined : value
    )
  );
}

/** A result's text with the ids of new blocks, which differ per run, evened out. */
function told(result: AgentToolResult): string {
  return result.content
    .map((part) => part.text)
    .join("\n")
    .replace(/\bb\d+\b/g, "bN");
}

const FIRST = "The first new paragraph, with a few words in it.";
const SECOND = "A second one: “quoted”, café, 🙂 and a\ttab.";

describe("createLiveEdits", () => {
  it("commits a burst of paragraphs in one preview revision", async () => {
    const opened = await open();
    const paragraphs = Array.from({ length: 100 }, (_, index) => ({ text: String(index) }));
    const input = { ops: [{ op: "insertParagraphs", paragraphs }] };
    const revision = opened.store.getRevision();
    stream(opened, "call", "turn", input, { size: JSON.stringify(input).length });
    expect(opened.store.getRevision()).toBe(revision + 1);
    expect(opened.texts().slice(-100)).toEqual(paragraphs.map(p => p.text));
    const ids = opened.live.getWriting()[0]!.blocks;
    await finish(opened, "call", "turn", input);
    expect(opened.store.getModel().nodes.slice(-100).map(node => node.blockId)).toEqual(ids);
    expect(opened.store.undo()).toBe(true);
    expect(opened.texts()).toEqual(ORIGINAL);
  });

  it("retains the user's changes to a preview when a tool finishes or is abandoned", async () => {
    for (const complete of [true, false]) {
      const opened = await open();
      const input = { ops: [{ op: "insertParagraphs", paragraphs: [{ text: FIRST }, { text: SECOND }] }] };
      stream(opened, "call", "turn", input);
      const block = opened.live.getWriting()[0]!.blocks[0]!;
      const session = createDocxSession(opened.store);
      expect(session.apply([{ op: "setText", block, text: "Edited by hand" }], { origin: "user" }).ok).toBe(true);
      if (complete) {
        expect((await finish(opened, "call", "turn", input)).isError).toBe(true);
      } else {
        opened.live.settle();
      }
      expect(opened.texts()).toEqual([...ORIGINAL, "Edited by hand"]);
    }
  });

  it("ignores an interrupted call after another document loads", async () => {
    const { model } = await loadDocx(BODY);
    const store = createDocxMemoryStore(model);
    const opened = follow(store);
    const input = { ops: [{ op: "insertParagraphs", paragraphs: [{ text: FIRST }] }] };
    stream(opened, "call", "turn", input);
    const other = (await loadDocx(p("New document"))).model;
    store.load(other);
    expect(opened.live.getWriting()).toEqual([]);
    expect((await finish(opened, "call", "turn", input)).isError).toBe(true);
    expect(store.getModel()).toBe(other);
  });

  it("waits for an unambiguous quote and preserves a user's edit to a streaming replacement", async () => {
    const opened = await open(p("word and word."));
    const block = opened.short(0);
    const late = { ops: [{ op: "replaceText", block, find: "word", replace: "the new phrase", occurrence: 2 }] };
    const json = JSON.stringify(late);
    const at = json.indexOf('"occurrence"');
    stream(opened, "a", "turn", json, { upTo: at });
    expect(opened.texts()).toEqual(["word and word."]);
    opened.live.handle({ type: "tool-input-delta", id: "a", delta: json.slice(at) }, "turn");
    opened.waiting.shift()!();
    expect(opened.texts()).toEqual(["word and the."]);
    const pending = finish(opened, "a", "turn", late);
    const session = createDocxSession(opened.store);
    expect(session.apply([{ op: "setText", block, text: "Edited here." }], { origin: "user" }).ok).toBe(true);
    opened.live.flush();
    expect((await pending).isError).toBe(true);
    expect(opened.texts()).toEqual(["Edited here."]);
  });

  it("shows added paragraphs as their text arrives", async () => {
    const opened = await open();
    const input = {
      ops: [
        {
          op: "insertParagraphs",
          after: opened.short(0),
          paragraphs: [{ text: FIRST }, { text: SECOND }],
        },
      ],
    };
    const seen: string[][] = [];
    stream(opened, "call-1", "turn-1", input, {
      size: 5,
      onPiece: () => seen.push(opened.texts()),
    });

    // Nothing but the new paragraphs ever changes, they only ever grow, and
    // they are where they belong from the first word on.
    for (const texts of seen) {
      const added = texts.slice(1, texts.length - 3);
      expect([texts[0], ...texts.slice(-3)]).toEqual(ORIGINAL);
      expect(added.length).toBeLessThanOrEqual(2);
      expect(FIRST.startsWith(added[0] ?? "")).toBe(true);
      expect(SECOND.startsWith(added[1] ?? "")).toBe(true);
      // The second paragraph does not begin before the first has ended.
      expect(added.length < 2 || added[0] === FIRST).toBe(true);
    }
    const lengths = seen.map((texts) => texts.join("").length);
    expect(lengths).toEqual([...lengths].sort((a, b) => a - b));
    // It really did arrive in many steps, not in one at the end.
    expect(new Set(lengths).size).toBeGreaterThan(10);
    expect(seen.at(-1)).toEqual([ORIGINAL[0], FIRST, SECOND, ...ORIGINAL.slice(1)]);

    const shownAs = opened.live.getWriting();
    expect(shownAs).toHaveLength(1);
    expect(shownAs[0]!.toolCallId).toBe("call-1");
    expect(shownAs[0]!.blocks).toEqual([
      idAt(opened.store.getModel(), 1),
      idAt(opened.store.getModel(), 2),
    ]);

    const result = await finish(opened, "call-1", "turn-1", input);
    expect(result.isError).toBeUndefined();
    expect(opened.live.getWriting()).toEqual([]);

    // Exactly what the edit tool does when nothing was shown early.
    const twin = await open();
    const expected = await twin.plain(input, "turn-1");
    expect(opened.texts()).toEqual(twin.texts());
    expect(shape(opened.store.getModel())).toEqual(shape(twin.store.getModel()));
    expect(told(result)).toBe(told(expected));
    // The blocks the user watched being written are the blocks that stay.
    expect([
      idAt(opened.store.getModel(), 1),
      idAt(opened.store.getModel(), 2),
    ]).toEqual(shownAs[0]!.blocks);
    expect(
      (result.structuredContent as { revision: number }).revision
    ).toBe(opened.store.getRevision());
  });

  it("makes one undo step of everything a turn showed and did", async () => {
    for (const opened of [await open(), await openEditor()]) {
      const first = {
        ops: [
          {
            op: "insertParagraphs",
            after: opened.short(0),
            paragraphs: [{ text: FIRST }],
          },
        ],
      };
      stream(opened, "call-1", "turn-1", first);
      await finish(opened, "call-1", "turn-1", first);
      const second = {
        ops: [
          { op: "replaceText", block: opened.short(2), find: "Bravo", replace: "Beta" },
          { op: "insertParagraphs", paragraphs: [{ text: SECOND }] },
        ],
      };
      stream(opened, "call-2", "turn-1", second);
      await finish(opened, "call-2", "turn-1", second);
      expect(opened.texts()).toEqual([
        "Alpha one",
        FIRST,
        "Beta two",
        "Charlie three",
        "Delta four",
        SECOND,
      ]);

      expect(opened.store.undo()).toBe(true);
      expect(opened.texts()).toEqual(ORIGINAL);
      expect(opened.store.canUndo()).toBe(false);
      expect(opened.store.redo()).toBe(true);
      expect(opened.texts()).toHaveLength(6);
    }
  });

  it("does not act on an id that has only half arrived", async () => {
    const opened = await open(
      Array.from({ length: 13 }, (_, index) => p(`Paragraph ${index}`)).join("")
    );
    const all = Array.from({ length: 13 }, (_, index) => opened.short(index));
    // Two ids of which one begins with the other.
    const long = all.find((id) => all.some((other) => other !== id && id.startsWith(other)))!;
    const brief = all.find((id) => id !== long && long.startsWith(id))!;
    expect(long && brief).toBeTruthy();
    // The text comes before the place it goes, which a model may do.
    const text = `{"ops":[{"op":"insertParagraphs","paragraphs":[{"text":"New here"}],"after":${JSON.stringify(long)}}]}`;

    stream(opened, "call-1", "turn-1", text, {
      size: 1,
      onPiece: () => {
        const texts = opened.texts();
        const at = texts.indexOf(`Paragraph ${all.indexOf(brief)}`);
        expect(texts[at + 1]?.startsWith("New")).not.toBe(true);
      },
    });
    const texts = opened.texts();
    expect(texts[texts.indexOf(`Paragraph ${all.indexOf(long)}`) + 1]).toBe("New here");
    expect(texts).toHaveLength(14);

    await finish(opened, "call-1", "turn-1", JSON.parse(text));
    expect(opened.texts()).toEqual(texts);
  });

  it("takes back what it showed when the call never runs", async () => {
    for (const end of ["tool-abandoned", "settle"] as const) {
      for (const [kind, opened] of [
        ["memory", await open()],
        ["editor", await openEditor()],
      ] as const) {
        const input = {
          ops: [
            {
              op: "insertParagraphs",
              after: opened.short(1),
              paragraphs: [{ text: FIRST }, { text: SECOND }],
            },
          ],
        };
        stream(opened, "call-1", "turn-1", input, {
          upTo: JSON.stringify(input).indexOf("second one"),
        });
        expect(opened.texts()).toHaveLength(6);
        expect(opened.live.getWriting()).toHaveLength(1);

        if (end === "settle") {
          opened.live.settle();
        } else {
          opened.live.handle({ type: "tool-abandoned", id: "call-1" }, "turn-1");
        }
        expect(opened.texts()).toEqual(ORIGINAL);
        expect(opened.live.getWriting()).toEqual([]);
        if (kind === "editor") {
          // Nothing came of it, so the editor has nothing to undo.
          expect(opened.store.canUndo()).toBe(false);
        }
        // More of the same call arriving late shows nothing.
        opened.live.handle(
          { type: "tool-input-delta", id: "call-1", delta: "x" },
          "turn-1"
        );
        opened.live.flush();
        expect(opened.texts()).toEqual(ORIGINAL);
      }
    }
  });

  it("ends where the edit tool ends, whatever was showing", async () => {
    const build = (opened: Opened) => ({
      ops: [
        { op: "deleteBlock", block: opened.short(1) },
        // Refused when it runs: the block it names is gone by then.
        {
          op: "insertParagraphs",
          after: opened.short(1),
          paragraphs: [{ text: "Never stays" }],
        },
        { op: "replaceText", block: opened.short(2), find: "three", replace: "3" },
        {
          op: "insertParagraphs",
          before: opened.short(3),
          paragraphs: [
            { text: "A heading", heading: 2 },
            { text: FIRST, align: "center" },
            { text: "" },
          ],
        },
        { op: "insertParagraphs", paragraphs: [{ text: "At the end", heading: 0 }] },
      ],
    });
    const opened = await open();
    const input = build(opened);
    let sawRefused = false;
    stream(opened, "call-1", "turn-1", input, {
      size: 3,
      onPiece: () => {
        sawRefused ||= opened.texts().includes("Never stays");
      },
    });
    expect(sawRefused).toBe(true);
    expect(opened.texts()).toContain("Bravo two");
    expect(opened.texts()).toContain("Charlie 3");

    const result = await finish(opened, "call-1", "turn-1", input);
    const twin = await open();
    const expected = await twin.plain(build(twin), "turn-1");
    expect(opened.texts()).toEqual([
      "Alpha one",
      "Charlie 3",
      "A heading",
      FIRST,
      "",
      "Delta four",
      "At the end",
    ]);
    expect(opened.texts()).toEqual(twin.texts());
    expect(shape(opened.store.getModel())).toEqual(shape(twin.store.getModel()));
    expect(told(result)).toBe(told(expected));
    expect(told(result)).toContain("refused");
    // The same facts as data, down to the revision the document is now at.
    expect(Object.keys(result.structuredContent ?? {}).sort()).toEqual(
      Object.keys(expected.structuredContent ?? {}).sort()
    );
    expect(result.structuredContent?.revision).toBe(opened.store.getRevision());
    expect(expected.structuredContent?.revision).toBe(twin.store.getRevision());
  });

  it("styles a paragraph once its style has arrived", async () => {
    const opened = await open();
    const input = {
      ops: [
        {
          op: "insertParagraphs",
          after: opened.short(0),
          paragraphs: [{ text: "Overview", heading: 1 }, { text: FIRST }],
        },
      ],
    };
    const text = JSON.stringify(input);
    const headingOf = (index: number): unknown =>
      (opened.store.getModel().nodes[index] as { style?: { headingLevel?: number } })
        .style?.headingLevel;
    stream(opened, "call-1", "turn-1", input, { upTo: text.indexOf(',"heading"') });
    expect(opened.texts()[1]).toBe("Overview");
    expect(headingOf(1)).toBeUndefined();

    opened.live.handle(
      { type: "tool-input-delta", id: "call-1", delta: text.slice(text.indexOf(',"heading"'), text.indexOf(FIRST) + 4) },
      "turn-1"
    );
    opened.live.flush();
    expect(headingOf(1)).toBe(1);
    expect(opened.texts()[2]).toBe(FIRST.slice(0, 4));
    expect(headingOf(2)).toBeUndefined();
  });

  it("keeps what the user did in the meantime", async () => {
    const opened = await open();
    const input = {
      ops: [
        {
          op: "insertParagraphs",
          after: opened.short(0),
          paragraphs: [{ text: FIRST }, { text: SECOND }],
        },
      ],
    };
    const text = JSON.stringify(input);
    const delta = idAt(opened.store.getModel(), 3);
    stream(opened, "call-1", "turn-1", input, { upTo: text.indexOf("few words") });
    // The user types in another paragraph while the assistant is writing.
    opened.store.commit(
      (model) => {
        const edited = applyDocxOps(model, [
          { op: "setText", block: delta, text: "Delta four, edited by hand" },
        ]);
        return edited.ok ? edited.model : undefined;
      },
      { origin: "user" }
    );
    opened.live.handle(
      { type: "tool-input-delta", id: "call-1", delta: text.slice(text.indexOf("few words")) },
      "turn-1"
    );
    opened.live.flush();
    await finish(opened, "call-1", "turn-1", input);
    expect(opened.texts()).toEqual([
      "Alpha one",
      FIRST,
      SECOND,
      "Bravo two",
      "Charlie three",
      "Delta four, edited by hand",
    ]);
  });

  it("follows several calls at once and runs each on its own", async () => {
    const build = (opened: Opened) => [
      {
        ops: [
          {
            op: "insertParagraphs",
            after: opened.short(0),
            paragraphs: [{ text: FIRST }],
          },
        ],
      },
      {
        ops: [
          {
            op: "insertParagraphs",
            before: opened.short(3),
            paragraphs: [{ text: SECOND }, { text: "And a third." }],
          },
        ],
      },
    ];
    const opened = await open();
    const [a, b] = build(opened);
    stream(opened, "call-a", "turn-1", a);
    stream(opened, "call-b", "turn-1", b);
    expect(opened.live.getWriting().map((entry) => entry.toolCallId)).toEqual([
      "call-a",
      "call-b",
    ]);
    const results = [
      await finish(opened, "call-a", "turn-1", a),
      await finish(opened, "call-b", "turn-1", b),
    ];

    const twin = await open();
    const [ta, tb] = build(twin);
    const expected = [await twin.plain(ta, "turn-1"), await twin.plain(tb, "turn-1")];
    expect(opened.texts()).toEqual([
      "Alpha one",
      FIRST,
      "Bravo two",
      "Charlie three",
      SECOND,
      "And a third.",
      "Delta four",
    ]);
    expect(shape(opened.store.getModel())).toEqual(shape(twin.store.getModel()));
    expect(results.map(told)).toEqual(expected.map(told));
    expect(opened.store.undo()).toBe(true);
    expect(opened.texts()).toEqual(ORIGINAL);
  });

  it("paces a complete call from a harness that sends no argument deltas", async () => {
    const opened = await open();
    const input = {
      ops: [
        {
          op: "insertParagraphs",
          after: opened.short(0),
          paragraphs: [{ text: FIRST }],
        },
      ],
    };
    // No events at all, as from a harness that does not stream tool input.
    const call: AgentToolCall = { turnId: "turn-1", toolCallId: "call-1" };
    const pending = callAgentTool(opened.live.tools, "docx_edit", input, call);
    opened.waiting.shift()!();
    expect(opened.texts()[1]).toBe("The ");
    expect(opened.live.getWriting()[0]?.blocks).toEqual([idAt(opened.store.getModel(), 1)]);
    opened.live.flush();
    const result = await pending;
    const twin = await open();
    expect(told(result)).toBe(told(await twin.plain(input, "turn-1")));
    expect(opened.texts()).toEqual(twin.texts());

    const replace = {
      ops: [{ op: "replaceText", block: opened.short(0), find: "Alpha", replace: "Fresh" }],
    };
    stream(opened, "call-2", "turn-1", replace);
    expect(opened.texts()[0]).toBe("Fresh one");
    expect(opened.live.getWriting()[0]?.blocks).toEqual([idAt(opened.store.getModel(), 0)]);
    await finish(opened, "call-2", "turn-1", replace);
    expect(opened.texts()[0]).toBe("Fresh one");
  });

  it("catches up to a buffered draft in a bounded number of whole-word previews", async () => {
    const opened = await open();
    const text = Array.from({ length: 800 }, (_, i) => `word${i}`).join(" ");
    const input = { ops: [{ op: "insertParagraphs", paragraphs: [{ text }] }] };
    const pending = callAgentTool(opened.live.tools, "docx_edit", input, { turnId: "draft" });
    let frames = 0;
    while (opened.waiting.length) {
      opened.waiting.shift()!();
      frames++;
      expect(frames).toBeLessThanOrEqual(16);
      const shown = opened.texts().at(-1)!;
      expect(text.startsWith(shown)).toBe(true);
      if (shown !== text) expect(shown.endsWith(" ")).toBe(true);
    }
    expect(frames).toBeGreaterThan(1);
    expect((await pending).isError).toBeFalsy();
    expect(opened.texts()).toEqual([...ORIGINAL, text]);
    expect(opened.store.undo()).toBe(true);
    expect(opened.texts()).toEqual(ORIGINAL);
    expect(opened.store.canUndo()).toBe(false);
  });

  it("shows nothing in a document that cannot be changed", async () => {
    const opened = await open(BODY, { readOnly: true });
    const input = {
      ops: [
        {
          op: "insertParagraphs",
          after: opened.short(0),
          paragraphs: [{ text: FIRST }],
        },
      ],
    };
    stream(opened, "call-1", "turn-1", input);
    expect(opened.texts()).toEqual(ORIGINAL);
    expect(opened.live.getWriting()).toEqual([]);
    const result = await finish(opened, "call-1", "turn-1", input);
    expect(result.isError).toBe(true);
    expect(told(result)).toContain("cannot be changed");
    expect(opened.texts()).toEqual(ORIGINAL);
  });

  it("brings the document up to date on a timer, not on every piece", async () => {
    const opened = await open();
    const input = {
      ops: [
        {
          op: "insertParagraphs",
          after: opened.short(0),
          paragraphs: [{ text: FIRST }],
        },
      ],
    };
    const text = JSON.stringify(input);
    const cut = text.indexOf("new paragraph");
    opened.live.handle({ type: "tool-start", id: "call-1", name: "docx_edit" }, "turn-1");
    for (let at = 0; at < cut; at += 4) {
      opened.live.handle(
        { type: "tool-input-delta", id: "call-1", delta: text.slice(at, Math.min(at + 4, cut)) },
        "turn-1"
      );
    }
    // Many pieces, one update waiting, nothing shown yet.
    expect(opened.waiting).toHaveLength(1);
    expect(opened.texts()).toEqual(ORIGINAL);
    opened.waiting.shift()!();
    expect(opened.texts()[1]).toBe("The ");
    opened.waiting.shift()!();
    expect(opened.texts()[1]).toBe("The first ");
    expect(opened.waiting).toHaveLength(0);

    opened.live.handle(
      { type: "tool-input-delta", id: "call-1", delta: text.slice(cut) },
      "turn-1"
    );
    expect(opened.waiting).toHaveLength(1);
    const pending = finish(opened, "call-1", "turn-1", input);
    const frames = [];
    while (opened.waiting.length) {
      opened.waiting.shift()!();
      frames.push(opened.texts()[1]);
    }
    expect(frames.length).toBeGreaterThan(2);
    expect((await pending).isError).toBeUndefined();
    expect(opened.texts()[1]).toBe(FIRST);
  });
});
