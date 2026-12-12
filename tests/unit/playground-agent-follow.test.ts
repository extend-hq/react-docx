import { describe, expect, it } from "vitest";
import type { AgentChatState, ChatAssistantMessage, ChatPart, ChatToolPart, ChatToolState } from "../../apps/playground/src/agent/chat";
import { createEditFollower } from "../../apps/playground/src/agent/follow";

type Change = "changed" | "created" | "removed";

function tool(id: string, state: ChatToolState, touched: Array<[string, Change]> = [], name = "docx_edit"): ChatToolPart {
  return {
    id, name, state, type: "tool", inputText: "{}",
    result: { content: [], structuredContent: { touched: touched.map(([block, change]) => ({ block, change })) } },
  };
}

function state(parts: ChatPart[], writing: AgentChatState["writing"] = []): AgentChatState {
  const turn: ChatAssistantMessage = {
    id: "m", role: "assistant", turnId: "t", harness: "anthropic-sdk", model: "test",
    parts, status: "working", changes: [], reverted: false, detached: false,
  };
  return { messages: [turn], running: true, writing };
}

describe("following agent edits", () => {
  it("follows the latest streamed block and skips completed calls it already saw", () => {
    const follower = createEditFollower();
    const running = tool("write", "input");
    const landed = tool("edit", "done", [["a", "changed"]]);
    const writing = (blocks: string[]) => state([landed, running], [{ toolCallId: "write", blocks }]);
    follower.next(state([]));
    expect(follower.next(writing(["b"]))).toBe("b");
    expect(follower.next(writing(["b"]))).toBe("b");
    expect(follower.next(writing(["b", "c"]))).toBe("c");
    const finished = tool("write", "done", [["b", "created"], ["c", "created"]]);
    expect(follower.next(state([landed, finished]))).toBeUndefined();
  });

  it.each([
    { touched: [["a", "changed"], ["b", "changed"]], expected: "a" },
    { touched: [["a", "created"], ["b", "created"]], expected: "a" },
    { touched: [["a", "removed"], ["b", "changed"]], expected: "b" },
    { touched: [["a", "removed"]], expected: undefined },
  ] satisfies Array<{ touched: Array<[string, Change]>; expected: string | undefined }>)(
    "follows the first surviving block once ($touched)", ({ touched, expected }) => {
      const follower = createEditFollower();
      follower.next(state([tool("edit", "running")]));
      const finished = state([tool("edit", "done", touched)]);
      expect(follower.next(finished)).toBe(expected);
      expect(follower.next(finished)).toBeUndefined();
    }
  );

  it("skips old edits when the panel opens and takes the latest newly completed call", () => {
    const follower = createEditFollower();
    const old = tool("old", "done", [["a", "changed"]]);
    const first = tool("first", "done", [["b", "created"]]);
    const latest = tool("latest", "done", [["c", "changed"]]);
    expect(follower.next(state([old]))).toBeUndefined();
    expect(follower.next(state([old, first, latest]))).toBe("c");
    expect(follower.next(state([old, first, latest]))).toBeUndefined();
    const user = { id: "new", role: "user", text: "Next" } as const;
    expect(follower.next({ messages: [...state([latest]).messages, user], running: true, writing: [] })).toBeUndefined();
    expect(follower.next(state([tool("next", "done", [["d", "changed"]])]))).toBe("d");
  });

  it("ignores non-edit, empty, failed and unfinished parts", () => {
    const follower = createEditFollower();
    follower.next(state([]));
    expect(follower.next(state([
      { type: "text", text: "Reading." },
      tool("read", "done", [["a", "changed"]], "docx_read"),
      tool("failed", "failed", [["a", "changed"]]),
      tool("empty", "done"), tool("stopped", "abandoned"), tool("running", "running"), tool("input", "input"),
    ]))).toBeUndefined();
  });
});
