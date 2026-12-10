import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import {
  createDocxMemoryStore,
  indexDocxBlocks,
  shortDocxBlockId,
  type AgentToolResult,
  type DocxDocumentStore,
  type DocxMemoryStore,
} from "@extend-ai/react-docx-agent";
import {
  createAgentChat,
  type AgentChat,
  type ChatAssistantMessage,
  type ChatToolPart,
} from "../../apps/playground/src/agent/chat";
import {
  AgentHarnessError,
  type AgentModelConfig,
  type AgentToolCall,
  type AgentTurnRequest,
} from "../../apps/playground/src/agent/types";
import {
  getDocxEditorStore,
  useDocxEditor,
  type DocxEditorController,
} from "../../packages/react-viewer/src/editor";
import { bodyTexts, idAt, loadDocx, p } from "./agent-fixtures";

const BODY =
  p("Alpha one") + p("Bravo two") + p("Charlie three") + p("Delta four");
const ORIGINAL = ["Alpha one", "Bravo two", "Charlie three", "Delta four"];

const CONFIG: AgentModelConfig = {
  harness: "anthropic-sdk",
  provider: "anthropic",
  model: "test-model",
  apiKey: "test-key",
};
const APPLY = { readOnly: false, streamEdits: true };

/** What the stand-in model does in a turn, one step after another. */
type Step =
  | { say: string }
  | { think: string }
  | {
      call: string;
      /** The call's input, or what makes it from the turn's results so far. */
      input: unknown | ((results: AgentToolResult[]) => unknown);
      /** How many pieces the input arrives in. Default one. */
      pieces?: number;
      /** Milliseconds between two pieces, as a model takes time to write. */
      pace?: number;
    }
  /** Writes this much of a call's input, then waits to be stopped. */
  | { hang: string; input: unknown; upTo: number }
  | { fail: AgentHarnessError }
  | { usage: [number, number] };

interface Scripted {
  /** The script of each turn, in the order the turns are sent. */
  turns: Step[][];
  requests: AgentTurnRequest[];
  conversations: number;
  resets: number;
  /** Called after every piece of tool input. */
  onPiece?: () => void;
}

function scripted(...turns: Step[][]): Scripted {
  return { turns, requests: [], conversations: 0, resets: 0 };
}

function aborted(): DOMException {
  return new DOMException("The turn was stopped.", "AbortError");
}

/** A harness that plays a script instead of calling a model. */
function harnessFor(script: Scripted) {
  return {
    createConversation() {
      script.conversations += 1;
      return {
        async send(request: AgentTurnRequest) {
          script.requests.push(request);
          const steps = script.turns.shift() ?? [];
          const results: AgentToolResult[] = [];
          let calls = 0;
          for (const step of steps) {
            await Promise.resolve();
            if (request.signal.aborted) {
              throw aborted();
            }
            if ("say" in step) {
              request.onEvent({ type: "text", delta: step.say });
            } else if ("think" in step) {
              request.onEvent({ type: "reasoning", delta: step.think });
            } else if ("usage" in step) {
              request.onEvent({
                type: "usage",
                inputTokens: step.usage[0],
                outputTokens: step.usage[1],
              });
            } else if ("fail" in step) {
              throw step.fail;
            } else {
              calls += 1;
              const id = `call-${script.requests.length}-${calls}`;
              const name = "call" in step ? step.call : step.hang;
              const input =
                typeof step.input === "function"
                  ? (step.input as (made: AgentToolResult[]) => unknown)(results)
                  : step.input;
              const json = JSON.stringify(input);
              const end = "hang" in step ? step.upTo : json.length;
              const pieces = "call" in step ? (step.pieces ?? 1) : 1;
              const pace = "call" in step ? step.pace : undefined;
              const size = Math.max(1, Math.ceil(json.length / pieces));
              request.onEvent({ type: "tool-start", id, name });
              for (let at = 0; at < end; at += size) {
                request.onEvent({
                  type: "tool-input-delta",
                  id,
                  delta: json.slice(at, Math.min(at + size, end)),
                });
                if (pace) {
                  await new Promise((resolve) => setTimeout(resolve, pace));
                }
                script.onPiece?.();
              }
              if ("hang" in step) {
                await new Promise<void>((resolve) => {
                  request.signal.addEventListener("abort", () => resolve(), {
                    once: true,
                  });
                });
                request.onEvent({ type: "tool-abandoned", id });
                throw aborted();
              }
              request.onEvent({ type: "tool-input", id, input });
              const tool = request.tools.find(
                (candidate) => candidate.name === name
              )!;
              const context: AgentToolCall = {
                turnId: request.turnId,
                toolCallId: id,
              };
              const result = await tool.execute(input, context);
              results.push(result);
              request.onEvent({ type: "tool-result", id, result });
            }
          }
          return { stopReason: "done" as const };
        },
        reset() {
          script.resets += 1;
        },
      };
    },
  };
}

interface Opened {
  store: DocxDocumentStore & { canUndo(): boolean };
  chat: AgentChat;
  script: Scripted;
  texts(): string[];
  /** The id a model would be shown for the body block at `index`. */
  short(index: number): string;
  assistant(index?: number): ChatAssistantMessage;
}

function chatOver(store: Opened["store"], script: Scripted): Opened {
  const chat = createAgentChat({
    store,
    loadHarness: async () => harnessFor(script),
    describe: (config) => config.model,
  });
  return {
    store,
    chat,
    script,
    texts: () => bodyTexts(store.getModel()),
    short: (index) =>
      shortDocxBlockId(
        indexDocxBlocks(store.getModel()),
        idAt(store.getModel(), index)
      ),
    assistant: (index = -1) =>
      chat
        .getState()
        .messages.filter(
          (message): message is ChatAssistantMessage =>
            message.role === "assistant"
        )
        .at(index)!,
  };
}

async function open(script: Scripted, body = BODY): Promise<Opened> {
  const { model } = await loadDocx(body);
  return chatOver(createDocxMemoryStore(model), script);
}

/** The same, over the store of a real editor and its undo history. */
async function openEditor(script: Scripted, body = BODY): Promise<Opened> {
  const { model } = await loadDocx(body);
  let editor: DocxEditorController | undefined;
  renderToStaticMarkup(
    React.createElement(function EditorProbe(): null {
      editor = useDocxEditor({ starterModel: model });
      return null;
    })
  );
  return chatOver(getDocxEditorStore(editor!), script);
}

function tools(message: ChatAssistantMessage): ChatToolPart[] {
  return message.parts.filter(
    (part): part is ChatToolPart => part.type === "tool"
  );
}

describe("the playground's assistant conversation", () => {
  it("turns a turn's events into one message, in the order things happened", async () => {
    const script = scripted([]);
    const opened = await open(script);
    script.turns[0] = [
      { think: "The user wants " },
      { think: "a small fix." },
      { say: "Let me " },
      { say: "look." },
      { call: "docx_read", input: {} },
      {
        call: "docx_edit",
        input: {
          ops: [
            {
              op: "replaceText",
              block: opened.short(1),
              find: "two",
              replace: "2",
            },
          ],
        },
      },
      { say: "Done." },
      { usage: [1200, 34] },
    ];

    await opened.chat.send("  Fix Bravo  ", CONFIG, APPLY);

    const { messages, running } = opened.chat.getState();
    expect(running).toBe(false);
    expect(messages.map((message) => message.role)).toEqual([
      "user",
      "assistant",
    ]);
    expect(messages[0]).toMatchObject({ role: "user", text: "Fix Bravo" });

    const reply = opened.assistant();
    expect(reply.status).toBe("done");
    expect(reply.stopReason).toBe("done");
    expect(reply.model).toBe("test-model");
    expect(reply.usage).toEqual({ inputTokens: 1200, outputTokens: 34 });
    expect(
      reply.parts.map((part) =>
        part.type === "tool" ? `${part.name}:${part.state}` : part.type
      )
    ).toEqual([
      "reasoning",
      "text",
      "docx_read:done",
      "docx_edit:done",
      "text",
    ]);
    expect(reply.parts[0]).toMatchObject({
      text: "The user wants a small fix.",
      done: true,
    });
    expect(reply.parts[1]).toMatchObject({ text: "Let me look." });
    expect(tools(reply)[1]!.input).toEqual({
      ops: [
        { op: "replaceText", block: opened.short(1), find: "two", replace: "2" },
      ],
    });

    expect(opened.texts()).toEqual([
      "Alpha one",
      "Bravo 2",
      "Charlie three",
      "Delta four",
    ]);
    expect(reply.changes).toEqual([
      {
        block: idAt(opened.store.getModel(), 1),
        change: "changed",
        preview: "Bravo 2",
      },
    ]);
  });

  it("gives the model the document tools, the instructions and the turn id", async () => {
    const script = scripted([{ say: "Hello." }], [{ say: "Again." }]);
    const opened = await open(script);

    await opened.chat.send("Hi", CONFIG, APPLY);
    await opened.chat.send("Hi again", CONFIG, APPLY);

    const [first, second] = script.requests;
    expect(first!.tools.map((tool) => tool.name)).toEqual([
      "docx_read",
      "docx_find",
      "docx_edit",
    ]);
    expect(first!.system).toContain("docx_edit");
    expect(first!.prompt).toBe("Hi");
    expect(first!.config).toBe(CONFIG);
    // One conversation, and a turn id of its own for every turn.
    expect(script.conversations).toBe(1);
    expect(second!.turnId).not.toBe(first!.turnId);
    expect(opened.assistant(0).turnId).toBe(first!.turnId);
  });

  it("lets the model read but not edit when the turn is read only", async () => {
    const script = scripted([{ say: "It has four paragraphs." }]);
    const opened = await open(script);

    await opened.chat.send("How long is it?", CONFIG, {
      readOnly: true,
      streamEdits: true,
    });

    const request = script.requests[0]!;
    expect(request.tools.map((tool) => tool.name)).toEqual([
      "docx_read",
      "docx_find",
    ]);
    expect(request.system).toContain("cannot change the document");
  });

  it("puts what the user is looking at in front of the message, in a tag of its own", async () => {
    const { model } = await loadDocx(BODY);
    const memory = createDocxMemoryStore(model);
    const block = idAt(memory.getModel(), 1);
    const script = scripted([{ say: "Bravo." }]);
    const opened = chatOver(
      {
        ...memory,
        view: {
          reveal: () => true,
          select: () => true,
          getContext: () => ({
            selection: {
              start: { block, offset: 0 },
              end: { block, offset: 5 },
            },
            visibleBlocks: [block],
          }),
        },
      },
      script
    );

    expect(opened.chat.getSelection()).toBe("Bravo");
    await opened.chat.send("Make this bold", CONFIG, APPLY);

    const request = script.requests[0]!;
    expect(request.prompt).toBe("Make this bold");
    expect(request.context).toMatch(
      /^<document_context>\n[\s\S]*"Bravo"[\s\S]*\n<\/document_context>$/
    );
    expect(opened.chat.getState().messages[0]).toMatchObject({
      role: "user",
      text: "Make this bold",
    });
  });

  it("shows added paragraphs while they are written, and lists them when done", async () => {
    const script = scripted([]);
    const opened = await openEditor(script);
    const during: string[][] = [];
    script.onPiece = () => during.push(opened.texts());
    script.turns[0] = [
      {
        call: "docx_edit",
        pieces: 12,
        pace: 12,
        input: {
          ops: [
            {
              op: "insertParagraphs",
              after: opened.short(1),
              paragraphs: [
                { text: "First new paragraph." },
                { text: "Second new paragraph." },
              ],
            },
          ],
        },
      },
      { say: "Added two paragraphs." },
    ];

    await opened.chat.send("Add two paragraphs", CONFIG, APPLY);

    // Part of the text was in the document before the call had all arrived.
    expect(
      during.some(
        (texts) =>
          texts.length > ORIGINAL.length &&
          !texts.includes("Second new paragraph.")
      )
    ).toBe(true);
    expect(opened.texts()).toEqual([
      "Alpha one",
      "Bravo two",
      "First new paragraph.",
      "Second new paragraph.",
      "Charlie three",
      "Delta four",
    ]);
    const reply = opened.assistant();
    expect(tools(reply)[0]).toMatchObject({ state: "done" });
    expect(reply.changes.map(({ change, preview }) => [change, preview])).toEqual([
      ["created", "First new paragraph."],
      ["created", "Second new paragraph."],
    ]);
    expect(opened.chat.getState().writing).toEqual([]);

    // The whole turn is one step to undo.
    expect(opened.store.undo()).toBe(true);
    expect(opened.texts()).toEqual(ORIGINAL);
    expect(opened.store.canUndo()).toBe(false);
  });

  it("edits all at once when streaming into the document is switched off", async () => {
    const script = scripted([]);
    const opened = await open(script);
    const during: string[][] = [];
    script.onPiece = () => during.push(opened.texts());
    script.turns[0] = [
      {
        call: "docx_edit",
        pieces: 10,
        input: {
          ops: [
            {
              op: "insertParagraphs",
              after: opened.short(3),
              paragraphs: [{ text: "Echo five" }],
            },
          ],
        },
      },
    ];

    await opened.chat.send("Add one", CONFIG, {
      readOnly: false,
      streamEdits: false,
    });

    expect(during.every((texts) => texts.length === ORIGINAL.length)).toBe(true);
    expect(opened.texts()).toEqual([...ORIGINAL, "Echo five"]);
  });

  it("works out what a turn came to over several calls", async () => {
    const script = scripted([]);
    const opened = await open(script);
    const bravo = idAt(opened.store.getModel(), 1);
    const delta = idAt(opened.store.getModel(), 3);
    script.turns[0] = [
      {
        call: "docx_edit",
        input: {
          ops: [
            { op: "setText", block: opened.short(1), text: "Bravo, first" },
            {
              op: "insertParagraphs",
              after: opened.short(1),
              paragraphs: [{ text: "Brought in" }],
            },
          ],
        },
      },
      {
        call: "docx_edit",
        // The model takes the new paragraph's id from the first call's result.
        input: ([first]: AgentToolResult[]) => ({
          ops: [
            { op: "setText", block: opened.short(1), text: "Bravo, second" },
            {
              op: "deleteBlock",
              block: (
                first!.structuredContent!.touched as Array<{
                  block: string;
                  change: string;
                }>
              ).find((entry) => entry.change === "created")!.block,
            },
            { op: "deleteBlock", block: delta },
          ],
        }),
      },
    ];

    await opened.chat.send("Rework it", CONFIG, APPLY);

    expect(opened.texts()).toEqual(["Alpha one", "Bravo, second", "Charlie three"]);
    // The paragraph that came and went within the turn is no change at all.
    expect(opened.assistant().changes).toEqual([
      { block: bravo, change: "changed", preview: "Bravo, second" },
      { block: delta, change: "removed", preview: "Delta four" },
    ]);
  });

  it("takes a turn's changes out again, and only that turn's", async () => {
    const script = scripted([], []);
    const opened = await open(script);
    script.turns[0] = [
      {
        call: "docx_edit",
        input: {
          ops: [
            { op: "setText", block: opened.short(0), text: "Alpha, edited" },
            {
              op: "insertParagraphs",
              after: opened.short(0),
              paragraphs: [{ text: "Added by the first turn" }],
            },
          ],
        },
      },
    ];
    await opened.chat.send("First", CONFIG, APPLY);
    script.turns[0] = [
      {
        call: "docx_edit",
        input: {
          ops: [{ op: "setText", block: opened.short(4), text: "Delta, edited" }],
        },
      },
    ];
    await opened.chat.send("Second", CONFIG, APPLY);
    expect(opened.texts()).toEqual([
      "Alpha, edited",
      "Added by the first turn",
      "Bravo two",
      "Charlie three",
      "Delta, edited",
    ]);

    const first = opened.assistant(0);
    expect(opened.chat.revert(first.id)).toBe(true);

    expect(opened.texts()).toEqual([
      "Alpha one",
      "Bravo two",
      "Charlie three",
      "Delta, edited",
    ]);
    expect(opened.assistant(0).reverted).toBe(true);
    expect(opened.assistant(1).reverted).toBe(false);
    // Taking it out is itself a step the user can undo, and is done once.
    expect(opened.chat.revert(first.id)).toBe(false);
    expect(opened.store.undo()).toBe(true);
    expect(opened.texts()[1]).toBe("Added by the first turn");
  });

  it("takes back what was being written when the turn is stopped", async () => {
    const script = scripted([]);
    const opened = await openEditor(script);
    const input = {
      ops: [
        {
          op: "insertParagraphs",
          after: opened.short(0),
          paragraphs: [{ text: "A paragraph that will never be finished." }],
        },
      ],
    };
    script.turns[0] = [
      { say: "Writing." },
      { hang: "docx_edit", input, upTo: JSON.stringify(input).length - 12 },
    ];
    let seenWriting = false;
    const stopListening = opened.chat.subscribe(() => {
      if (opened.chat.getState().writing.length > 0) {
        seenWriting = true;
      }
    });

    const sent = opened.chat.send("Write something", CONFIG, APPLY);
    // Let the script run up to where it waits.
    await new Promise((resolve) => setTimeout(resolve, 80));
    expect(opened.chat.getState().running).toBe(true);
    expect(opened.texts().length).toBe(ORIGINAL.length + 1);
    expect(seenWriting).toBe(true);

    opened.chat.stop();
    await sent;
    stopListening();

    expect(opened.texts()).toEqual(ORIGINAL);
    expect(opened.store.canUndo()).toBe(false);
    const reply = opened.assistant();
    expect(reply.status).toBe("stopped");
    expect(reply.changes).toEqual([]);
    expect(tools(reply)[0]).toMatchObject({ state: "abandoned" });
    expect(opened.chat.getState()).toMatchObject({ running: false, writing: [] });
  });

  it("says what went wrong when the provider fails, and can go on", async () => {
    const script = scripted(
      [
        { say: "Let me" },
        { fail: new AgentHarnessError("auth", "The key was rejected.", 401) },
      ],
      [{ say: "Fine now." }]
    );
    const opened = await open(script);

    await opened.chat.send("Hello", CONFIG, APPLY);

    expect(opened.assistant()).toMatchObject({
      status: "failed",
      error: { kind: "auth", message: "The key was rejected." },
    });
    expect(opened.chat.getState().running).toBe(false);

    await opened.chat.send("Hello again", CONFIG, APPLY);
    expect(opened.assistant()).toMatchObject({ status: "done" });
    expect(script.conversations).toBe(1);
  });

  it("starts a new conversation when the harness or the model changes", async () => {
    const script = scripted([{ say: "One." }], [{ say: "Two." }]);
    const opened = await open(script);

    await opened.chat.send("First", CONFIG, APPLY);
    await opened.chat.send(
      "Second",
      { ...CONFIG, model: "another-model" },
      APPLY
    );

    expect(script.conversations).toBe(2);
    expect(
      opened.chat.getState().messages.map((message) => message.role)
    ).toEqual(["user", "assistant", "note", "user", "assistant"]);
    expect(opened.chat.getState().messages[2]).toMatchObject({
      text: expect.stringContaining("another-model"),
    });
  });

  it("starts a new conversation when the server or the API changes, and not when only the key does", async () => {
    const script = scripted(
      [{ say: "One." }],
      [{ say: "Two." }],
      [{ say: "Three." }],
      [{ say: "Four." }]
    );
    const opened = await open(script);

    await opened.chat.send("First", CONFIG, APPLY);
    // A key pasted again is the same account talking to the same server.
    await opened.chat.send("Second", { ...CONFIG, apiKey: "another-key" }, APPLY);
    expect(script.conversations).toBe(1);

    // What one server wrote into a history, such as signed reasoning, another
    // may not take back.
    const elsewhere = { ...CONFIG, baseURL: "http://127.0.0.1:9/v1" };
    await opened.chat.send("Third", elsewhere, APPLY);
    expect(script.conversations).toBe(2);

    // The two OpenAI APIs keep their histories in different shapes.
    await opened.chat.send(
      "Fourth",
      { ...elsewhere, openaiApi: "responses" },
      APPLY
    );
    expect(script.conversations).toBe(3);
    expect(
      opened.chat
        .getState()
        .messages.filter((message) => message.role === "note")
    ).toHaveLength(2);
  });

  it("answers one message at a time and ignores an empty one", async () => {
    const script = scripted([{ say: "One." }]);
    const opened = await open(script);

    await opened.chat.send("   ", CONFIG, APPLY);
    expect(opened.chat.getState().messages).toEqual([]);

    const first = opened.chat.send("First", CONFIG, APPLY);
    await opened.chat.send("Second, too soon", CONFIG, APPLY);
    await first;

    expect(script.requests.map((request) => request.prompt)).toEqual(["First"]);
    expect(opened.chat.getState().messages).toHaveLength(2);
  });

  it("forgets the conversation on reset and leaves the document alone", async () => {
    const script = scripted([]);
    const opened = await open(script);
    script.turns[0] = [
      {
        call: "docx_edit",
        input: {
          ops: [{ op: "setText", block: opened.short(0), text: "Alpha, edited" }],
        },
      },
    ];
    await opened.chat.send("Edit", CONFIG, APPLY);

    opened.chat.reset();

    expect(opened.chat.getState()).toEqual({
      messages: [],
      running: false,
      writing: [],
    });
    expect(script.resets).toBe(1);
    expect(opened.texts()[0]).toBe("Alpha, edited");
  });

  it("ends the conversation when another document is opened", async () => {
    const script = scripted([], [{ say: "A new start." }]);
    const opened = await open(script);
    script.turns[0] = [
      {
        call: "docx_edit",
        input: {
          ops: [{ op: "setText", block: opened.short(0), text: "Alpha, edited" }],
        },
      },
    ];
    await opened.chat.send("Edit", CONFIG, APPLY);
    const edited = opened.assistant();

    const { model } = await loadDocx(p("Another document"));
    (opened.store as DocxMemoryStore).load(model);

    expect(opened.chat.getState().messages.at(-1)).toMatchObject({
      role: "note",
    });
    expect(opened.assistant()).toMatchObject({ id: edited.id, detached: true });
    // Its changes were made to a document that is gone.
    expect(opened.chat.revert(edited.id)).toBe(false);
    expect(opened.texts()).toEqual(["Another document"]);

    await opened.chat.send("Hello", CONFIG, APPLY);
    expect(script.conversations).toBe(2);
    expect(opened.assistant()).toMatchObject({ status: "done", detached: false });
  });
});
