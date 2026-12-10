import { describe, expect, it } from "vitest";
import type { AgentToolResult } from "@extend-ai/react-docx-agent";
import type {
  AgentChatState,
  ChatAssistantMessage,
  ChatMessage,
  ChatPart,
  ChatToolPart,
  ChatToolState,
} from "../../apps/playground/src/agent/chat";
import { createEditFollower } from "../../apps/playground/src/agent/follow";

type Touched = Array<[block: string, change: "changed" | "created" | "removed"]>;

function result(touched: Touched, isError = false): AgentToolResult {
  return {
    content: [{ type: "text", text: "" }],
    structuredContent: {
      applied: touched.length,
      touched: touched.map(([block, change]) => ({ block, change })),
    },
    ...(isError ? { isError: true } : {}),
  };
}

function tool(
  id: string,
  state: ChatToolState,
  touched: Touched = [],
  name = "docx_edit"
): ChatToolPart {
  return {
    type: "tool",
    id,
    name,
    inputText: "{}",
    state,
    ...(state === "done" || state === "failed"
      ? { result: result(touched, state === "failed") }
      : {}),
  };
}

function turn(
  parts: ChatPart[],
  status: ChatAssistantMessage["status"] = "working"
): ChatAssistantMessage {
  return {
    id: "m-1",
    role: "assistant",
    turnId: "t-1",
    harness: "anthropic-sdk",
    model: "test-model",
    parts,
    status,
    changes: [],
    reverted: false,
    detached: false,
  };
}

const ASKED: ChatMessage = { id: "u-1", role: "user", text: "Please edit." };

function state(
  messages: ChatMessage[],
  writing: AgentChatState["writing"] = []
): AgentChatState {
  return { messages, running: true, writing };
}

describe("following the assistant", () => {
  it("has nowhere to go while nothing is being done", () => {
    const follower = createEditFollower();
    expect(follower.next(state([]))).toBeUndefined();
    expect(follower.next(state([ASKED]))).toBeUndefined();
    expect(follower.next(state([ASKED, turn([])]))).toBeUndefined();
    expect(
      follower.next(state([ASKED, turn([{ type: "text", text: "Reading." }])]))
    ).toBeUndefined();
  });

  it("stays with the paragraph being written", () => {
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([])]));
    const call = tool("call-1", "input");

    const writing = (blocks: string[]): AgentChatState =>
      state([ASKED, turn([call])], [{ toolCallId: "call-1", blocks }]);
    expect(follower.next(writing(["n1"]))).toBe("n1");
    // Asked again with every piece of text: the same paragraph.
    expect(follower.next(writing(["n1"]))).toBe("n1");
    expect(follower.next(writing(["n1", "n2"]))).toBe("n2");
    expect(follower.next(writing(["n1", "n2", "n3"]))).toBe("n3");
  });

  it("does not go back to the start of an edit it followed while it was written", () => {
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([])]));
    follower.next(
      state(
        [ASKED, turn([tool("call-1", "input")])],
        [{ toolCallId: "call-1", blocks: ["n1", "n2", "n3"] }]
      )
    );

    const done = tool("call-1", "done", [
      ["n1", "created"],
      ["n2", "created"],
      ["n3", "created"],
    ]);
    expect(follower.next(state([ASKED, turn([done])]))).toBeUndefined();
    expect(follower.next(state([ASKED, turn([done], "done")]))).toBeUndefined();
  });

  it("goes once to an edit that arrives whole, at the first block it touched", () => {
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([])]));
    follower.next(state([ASKED, turn([tool("call-1", "running")])]));

    const done = tool("call-1", "done", [
      ["b7", "changed"],
      ["b2", "changed"],
    ]);
    expect(follower.next(state([ASKED, turn([done])]))).toBe("b7");
    // The page is the user's again until something else lands.
    expect(follower.next(state([ASKED, turn([done])]))).toBeUndefined();
    expect(follower.next(state([ASKED, turn([done], "done")]))).toBeUndefined();
  });

  it("goes to new paragraphs that were not shown while they were written", () => {
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([tool("call-1", "input")])]));

    const done = tool("call-1", "done", [
      ["n1", "created"],
      ["n2", "created"],
    ]);
    expect(follower.next(state([ASKED, turn([done])]))).toBe("n1");
  });

  it("goes to what is left when an edit also removed blocks, and nowhere when that is all it did", () => {
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([])]));

    const mixed = tool("call-1", "done", [
      ["b3", "removed"],
      ["b4", "changed"],
    ]);
    expect(follower.next(state([ASKED, turn([mixed])]))).toBe("b4");

    const removal = tool("call-2", "done", [["b5", "removed"]]);
    expect(follower.next(state([ASKED, turn([mixed, removal])]))).toBeUndefined();
  });

  it("takes the latest when several edits land between two looks", () => {
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([])]));

    const first = tool("call-1", "done", [["b1", "changed"]]);
    const second = tool("call-2", "done", [["b9", "changed"]]);
    expect(follower.next(state([ASKED, turn([first, second])]))).toBe("b9");
    expect(follower.next(state([ASKED, turn([first, second])]))).toBeUndefined();
  });

  it("goes to each edit of a turn as it lands", () => {
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([])]));

    const first = tool("call-1", "done", [["b1", "changed"]]);
    expect(follower.next(state([ASKED, turn([first])]))).toBe("b1");
    const second = tool("call-2", "done", [["b9", "changed"]]);
    expect(
      follower.next(state([ASKED, turn([first, tool("call-2", "running")])]))
    ).toBeUndefined();
    expect(follower.next(state([ASKED, turn([first, second])]))).toBe("b9");
  });

  it("prefers the paragraph being written to an edit that has just landed", () => {
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([])]));

    const landed = tool("call-1", "done", [["b1", "changed"]]);
    const writing = tool("call-2", "input");
    expect(
      follower.next(
        state(
          [ASKED, turn([landed, writing])],
          [{ toolCallId: "call-2", blocks: ["n1"] }]
        )
      )
    ).toBe("n1");
    // And does not come back for the one it passed over.
    expect(follower.next(state([ASKED, turn([landed, writing])]))).toBeUndefined();
  });

  it("leaves alone the edits that were made before it began", () => {
    // The panel is opened again on a finished turn, or mid-turn.
    const earlier = tool("call-1", "done", [["b1", "changed"]]);

    const reopened = createEditFollower();
    expect(
      reopened.next(state([ASKED, turn([earlier], "done")]))
    ).toBeUndefined();
    expect(
      reopened.next(state([ASKED, turn([earlier], "done")]))
    ).toBeUndefined();

    const midTurn = createEditFollower();
    expect(midTurn.next(state([ASKED, turn([earlier])]))).toBeUndefined();
    const next = tool("call-2", "done", [["b6", "changed"]]);
    expect(midTurn.next(state([ASKED, turn([earlier, next])]))).toBe("b6");
  });

  it("goes to the edits of the next turn", () => {
    const follower = createEditFollower();
    const first = turn([tool("call-1", "done", [["b1", "changed"]])], "done");
    follower.next(state([ASKED, first]));

    const again: ChatMessage = { id: "u-2", role: "user", text: "And this." };
    expect(follower.next(state([ASKED, first, again]))).toBeUndefined();
    const second: ChatAssistantMessage = {
      ...turn([tool("call-2", "done", [["b4", "changed"]])]),
      id: "m-2",
      turnId: "t-2",
    };
    expect(follower.next(state([ASKED, first, again, second]))).toBe("b4");
  });

  it("ignores calls that did not change the document", () => {
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([])]));

    const parts: ChatPart[] = [
      tool("call-1", "done", [["b1", "changed"]], "docx_read"),
      tool("call-2", "failed", [["b2", "changed"]]),
      tool("call-3", "abandoned"),
      tool("call-4", "running"),
      tool("call-5", "input"),
      // An edit the document refused in full reports nothing touched.
      tool("call-6", "done", []),
      { type: "reasoning", text: "Thinking.", done: true },
    ];
    expect(follower.next(state([ASKED, turn(parts)]))).toBeUndefined();
  });

  it("goes to an edit it first saw running", () => {
    // Also when that was the first thing it saw: only finished edits count
    // as having been there before it began.
    const follower = createEditFollower();
    follower.next(state([ASKED, turn([tool("call-1", "running")])]));
    expect(
      follower.next(
        state([ASKED, turn([tool("call-1", "done", [["b3", "changed"]])])])
      )
    ).toBe("b3");
  });
});
