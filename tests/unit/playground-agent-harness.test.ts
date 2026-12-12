import { createServer, type AddressInfo } from "node:net";
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import {
  createDocxMemoryStore,
  createDocxSession,
  createDocxTools,
  type AgentTool,
  type AgentToolResult,
  type DocxMemoryStore,
} from "@extend-ai/react-docx-agent";
import { loadHarness } from "../../apps/playground/src/agent/harness/index";
import { openaiApiOf } from "../../apps/playground/src/agent/harness/shared";
import { PROVIDERS } from "../../apps/playground/src/agent/settings";
import {
  AgentHarnessError,
  type AgentConversation,
  type AgentErrorKind,
  type AgentHarnessId,
  type AgentModelConfig,
  type AgentOpenAIApi,
  type AgentProviderId,
  type AgentTurnEvent,
  type AgentTurnResult,
} from "../../apps/playground/src/agent/types";
// @ts-ignore -- a plain Node script, without type declarations
import { startMockLlmServer as startUntyped } from "../../apps/playground/scripts/mock-llm-server.mjs";
import { bodyTexts, loadDocx, p } from "./agent-fixtures";

// Every harness is run against a local server that speaks the providers' wire
// formats, through the real SDK clients, over the real document tools. What
// the server's scripted model does with each prompt is described at the top
// of apps/playground/scripts/mock-llm-server.mjs.

interface MockMessage {
  role: "user" | "assistant" | "tool";
  text: string;
  name?: string;
  isError?: boolean;
  calls?: Array<{ id?: string; name: string; input: unknown }>;
}

interface MockRequest {
  api: "anthropic" | "openai" | "openai-responses" | "google";
  path: string;
  model: string;
  system: string;
  conversation: MockMessage[];
  body: unknown;
}

/** A request the mock turned away with an error status. */
interface MockRejection {
  api: MockRequest["api"];
  path: string;
  status: number;
  message: string;
}

interface MockLlmServer {
  url: string;
  port: number;
  requests: MockRequest[];
  rejections: MockRejection[];
  close(): Promise<void>;
}

/** The body of a request to the Responses API, as far as the tests look into it. */
interface ResponsesBody {
  model: string;
  instructions?: string;
  input: Array<Record<string, unknown>>;
  tools?: Array<Record<string, unknown>>;
  store?: boolean;
  stream?: boolean;
  include?: string[];
  reasoning?: { summary?: string; effort?: string };
  previous_response_id?: string;
}

const startMockLlmServer = startUntyped as (options?: {
  port?: number;
  chunkDelayMs?: number;
}) => Promise<MockLlmServer>;

interface Target {
  name: string;
  harness: AgentHarnessId;
  provider: AgentProviderId;
  model: string;
  /**
   * Which of OpenAI's APIs the settings name. Left out, the address decides,
   * and the mock is a custom address, so it is Chat Completions.
   */
  openaiApi?: AgentOpenAIApi;
  /** Whether the provider streams a tool call's input as it is written. */
  streamsToolInput: boolean;
  /** Whether the mock shows this client any reasoning. */
  reasons: boolean;
}

function target(harness: AgentHarnessId, provider: AgentProviderId, openaiApi?: AgentOpenAIApi): Target {
  const models = { openai: "gpt-mock", anthropic: "claude-opus-5-5", google: "gemini-mock" };
  return {
    name: [harness, provider, openaiApi].filter(Boolean).join(" / "),
    harness, provider, model: models[provider], ...(openaiApi && { openaiApi }),
    streamsToolInput: provider !== "google",
    reasons: provider !== "openai",
  };
}

const TARGETS = [
  target("anthropic-sdk", "anthropic"),
  target("openai-sdk", "openai"),
  target("ai-sdk", "anthropic"),
  target("ai-sdk", "openai"),
  target("ai-sdk", "google"),
  target("openai-sdk", "openai", "responses"),
  target("ai-sdk", "openai", "responses"),
];

/** The two OpenAI harnesses, with the choice of API left to the address. */
const OPENAI_TARGETS = TARGETS.filter(
  (target) => target.provider === "openai" && target.openaiApi === undefined
);
/** The same two, told to speak Responses. */
const RESPONSES_TARGETS = TARGETS.filter((target) => target.openaiApi === "responses");

/**
 * The API address of a server at `url`, as the panel keeps it: one for each
 * provider, the same whichever harness is in use.
 */
function addressOf(provider: AgentProviderId, url: string): string {
  switch (provider) {
    case "anthropic":
      return url;
    case "openai":
      return `${url}/v1`;
    case "google":
      return `${url}/v1beta`;
  }
}

/** The path each provider's requests arrive at. */
function endpointOf(target: Target): string {
  switch (target.provider) {
    case "anthropic":
      return "/v1/messages";
    case "openai":
      return target.openaiApi === "responses" ? "/v1/responses" : "/v1/chat/completions";
    case "google":
      return `/v1beta/models/${target.model}:streamGenerateContent`;
  }
}

const ORIGINAL = ["Alpha one", "Bravo two", "Charlie three"];
const SYSTEM = "You edit the Word document the user has open.";

let server: MockLlmServer;

beforeAll(async () => {
  server = await startMockLlmServer({ chunkDelayMs: 0 });
});

afterAll(async () => {
  await server.close();
});

/** One tool call, as the events of a turn reported it. */
interface ReportedCall {
  id: string;
  name: string;
  deltas: string[];
  hasInput: boolean;
  input?: unknown;
  result?: AgentToolResult;
  abandoned: boolean;
}

/**
 * The tool calls of a turn, read from its events. Fails when the events of a
 * call are out of the order the panel is promised: `tool-start`, the input in
 * pieces, then `tool-input` and `tool-result`, or `tool-abandoned`, all under
 * one id, with nothing after the call has ended.
 */
function reportedCalls(events: readonly AgentTurnEvent[]): ReportedCall[] {
  const calls = new Map<string, ReportedCall>();
  const callOf = (id: string): ReportedCall => {
    const call = calls.get(id);
    if (!call) {
      throw new Error(`An event came for the call ${id} before its tool-start.`);
    }
    if (call.result || call.abandoned) {
      throw new Error(`An event came for the call ${id} after it had ended.`);
    }
    return call;
  };
  for (const event of events) {
    switch (event.type) {
      case "tool-start":
        expect(calls.has(event.id), `second tool-start for ${event.id}`).toBe(false);
        calls.set(event.id, {
          id: event.id,
          name: event.name,
          deltas: [],
          hasInput: false,
          abandoned: false,
        });
        break;
      case "tool-input-delta": {
        const call = callOf(event.id);
        expect(call.hasInput, "input piece after tool-input").toBe(false);
        expect(event.delta).not.toBe("");
        call.deltas.push(event.delta);
        break;
      }
      case "tool-input": {
        const call = callOf(event.id);
        expect(call.hasInput, "second tool-input").toBe(false);
        call.hasInput = true;
        call.input = event.input;
        break;
      }
      case "tool-result": {
        const call = callOf(event.id);
        expect(call.hasInput, "tool-result without tool-input").toBe(true);
        call.result = event.result;
        break;
      }
      case "tool-abandoned":
        callOf(event.id).abandoned = true;
        break;
      default:
        break;
    }
  }
  return [...calls.values()];
}

interface Turn {
  result?: AgentTurnResult;
  error?: unknown;
  events: AgentTurnEvent[];
  calls: ReportedCall[];
  /** The model's reply text, all of the turn's steps together. */
  text: string;
  textDeltas: number;
  reasoning: string;
  /** What the mock server was asked during this turn. */
  requests: MockRequest[];
  /** What it turned away during this turn. */
  rejections: MockRejection[];
}

interface SendOptions {
  apiKey?: string;
  model?: string;
  baseURL?: string;
  openaiApi?: AgentOpenAIApi;
  context?: string;
  turnId?: string;
  maxSteps?: number;
  /** Aborts the turn as soon as this is true of the events so far. */
  abortWhen?: (events: readonly AgentTurnEvent[]) => boolean;
  /** Aborts the turn while the named tool is running. */
  abortDuringTool?: string;
}

interface Bench {
  store: DocxMemoryStore;
  conversation: AgentConversation;
  /** What each tool was run with, in order. */
  executions: Array<{ name: string; input: unknown; context: unknown }>;
  texts(): string[];
  send(prompt: string, options?: SendOptions): Promise<Turn>;
}

async function openBench(target: Target): Promise<Bench> {
  const { model } = await loadDocx(ORIGINAL.map((text) => p(text)).join(""));
  const store = createDocxMemoryStore(model);
  const { tools } = createDocxTools(createDocxSession(store));
  const executions: Bench["executions"] = [];
  // Set for the length of a turn that is to be aborted while a tool runs.
  let whileRunning: ((toolName: string) => Promise<void>) | undefined;
  const watched: AgentTool[] = tools.map((tool) => ({
    ...tool,
    async execute(input, context) {
      executions.push({ name: tool.name, input, context });
      await whileRunning?.(tool.name);
      return tool.execute(input, context);
    },
  }));
  const { createConversation } = await loadHarness(target.harness);
  const conversation = createConversation();
  let turns = 0;

  return {
    store,
    conversation,
    executions,
    texts: () => bodyTexts(store.getModel()),
    async send(prompt, options = {}) {
      turns += 1;
      const controller = new AbortController();
      const events: AgentTurnEvent[] = [];
      const firstRequest = server.requests.length;
      const firstRejection = server.rejections.length;
      const openaiApi = options.openaiApi ?? target.openaiApi;
      const turn: Turn = {
        events,
        calls: [],
        text: "",
        textDeltas: 0,
        reasoning: "",
        requests: [],
        rejections: [],
      };
      whileRunning = async (toolName) => {
        if (toolName === options.abortDuringTool) {
          controller.abort();
          // The tool is slow enough for the harness to notice before it is done.
          await new Promise((resolve) => setTimeout(resolve, 25));
        }
      };
      try {
        turn.result = await conversation.send({
          config: {
            harness: target.harness,
            provider: target.provider,
            model: options.model ?? target.model,
            apiKey: options.apiKey ?? "test-key",
            baseURL: options.baseURL ?? addressOf(target.provider, server.url),
            ...(openaiApi === undefined ? {} : { openaiApi }),
          },
          system: SYSTEM,
          prompt,
          ...(options.context === undefined ? {} : { context: options.context }),
          tools: watched,
          turnId: options.turnId ?? `turn-${turns}`,
          ...(options.maxSteps === undefined ? {} : { maxSteps: options.maxSteps }),
          signal: controller.signal,
          onEvent: (event) => {
            events.push(event);
            if (!controller.signal.aborted && options.abortWhen?.(events)) {
              controller.abort();
            }
          },
        });
      } catch (error) {
        turn.error = error;
      } finally {
        whileRunning = undefined;
      }
      turn.calls = reportedCalls(events);
      for (const event of events) {
        if (event.type === "text") {
          turn.text += event.delta;
          turn.textDeltas += 1;
        } else if (event.type === "reasoning") {
          turn.reasoning += event.delta;
        }
      }
      turn.requests = server.requests.slice(firstRequest);
      turn.rejections = server.rejections.slice(firstRejection);
      return turn;
    },
  };
}

/** The name of the tool a call id belongs to, going by the events so far. */
function toolOf(events: readonly AgentTurnEvent[], id: string): string | undefined {
  for (const event of events) {
    if (event.type === "tool-start" && event.id === id) {
      return event.name;
    }
  }
  return undefined;
}

/** How many pieces of the named tool's input have been reported so far. */
function inputPieces(events: readonly AgentTurnEvent[], toolName: string): number {
  return events.filter(
    (event) =>
      event.type === "tool-input-delta" && toolOf(events, event.id) === toolName
  ).length;
}

/** A port on this machine that nothing is listening on. */
async function closedPort(): Promise<number> {
  const probe = createServer();
  await new Promise<void>((resolve) => probe.listen(0, "127.0.0.1", resolve));
  const { port } = probe.address() as AddressInfo;
  await new Promise<void>((resolve) => probe.close(() => resolve()));
  return port;
}

function expectAbortError(error: unknown): void {
  expect(error).toBeInstanceOf(DOMException);
  expect((error as DOMException).name).toBe("AbortError");
}

function expectHarnessError(error: unknown, kind: AgentErrorKind): AgentHarnessError {
  expect(error).toBeInstanceOf(AgentHarnessError);
  const harnessError = error as AgentHarnessError;
  expect(harnessError.kind, harnessError.message).toBe(kind);
  expect(harnessError.message.length).toBeGreaterThan(10);
  return harnessError;
}

/** A turn that went through: it ended "done" and every call ran. */
function expectDone(turn: Turn): void {
  expect(turn.error).toBeUndefined();
  expect(turn.result).toEqual({ stopReason: "done" });
  for (const call of turn.calls) {
    expect(call.abandoned, `${call.name} was abandoned`).toBe(false);
    expect(call.result, `${call.name} has no result`).toBeDefined();
  }
}

/** The conversation still works, and holds nothing of the turns before. */
async function expectFreshStart(bench: Bench): Promise<void> {
  const next = await bench.send('replace "two" with "2"');
  expectDone(next);
  expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
  expect(next.requests[0]!.conversation).toEqual([
    { role: "user", text: 'replace "two" with "2"' },
  ]);
}

const ALL_TARGETS = [
  ...TARGETS,
  target("langchain", "openai"),
  target("langchain", "openai", "responses"),
  target("google-adk", "google"),
];

it.each(ALL_TARGETS.filter(({ provider }) => provider === "google"))(
  "$name uses a token budget on older Gemini models",
  async target => {
    const bench = await openBench({ ...target, model: "gemini-2.5-pro" });
    const turn = await bench.send('replace "two" with "2"');
    expectDone(turn);
    for (const { body } of turn.requests) {
      expect(body).toMatchObject({
        generationConfig: { thinkingConfig: { thinkingBudget: 512, includeThoughts: true } },
      });
      expect(body).not.toHaveProperty("generationConfig.thinkingConfig.thinkingLevel");
    }
  }
);

describe.each(ALL_TARGETS)("agent harness: $name", (target) => {
  if (target.provider !== "openai" || target.openaiApi === "responses") {
    it.each(PROVIDERS[target.provider].models)("uses low effort across tool steps with $id", async ({ id }) => {
      const bench = await openBench({ ...target, model: id });
      const turn = await bench.send('replace "two" with "2"');
      expectDone(turn);
      expect(turn.requests).toHaveLength(3);
      for (const { body } of turn.requests) {
        if (target.provider === "openai") {
          expect(body).toMatchObject({ reasoning: { effort: "low" } });
        } else if (target.provider === "anthropic") {
          expect(body).toMatchObject({ output_config: { effort: "low" }, thinking: { type: "adaptive" } });
        } else {
          expect(body).toMatchObject({
            generationConfig: {
              thinkingConfig: {
                includeThoughts: true,
                thinkingLevel: target.harness === "google-adk" ? "LOW" : "low",
              },
            },
          });
        }
      }
    });
  }

  it("passes rich formatting and table edits through the shared schema", async () => {
    const bench = await openBench(target);
    const turn = await bench.send('bold "one" and table after "Charlie"');
    expectDone(turn);
    const nodes = bench.store.getModel().nodes;
    const paragraph = nodes[0]!;
    expect(paragraph.type === "paragraph" && paragraph.children.some(run =>
      run.type === "text" && run.text === "one" && run.style?.bold)).toBe(true);
    expect(nodes[3]).toMatchObject({ type: "table", rows: [{ cells: [{}, {}] }, { cells: [{}, {}] }] });
    expect(bench.store.undo()).toBe(true);
    expect(bench.texts()).toEqual(ORIGINAL);
  });

  it("streams the reply and executes tools with the model's call IDs and the user's context", async () => {
    const bench = await openBench(target);
    const prompt = 'replace "two" with "2"';
    const context = "<document_context>Selected: Bravo two</document_context>";
    const turn = await bench.send(prompt, { context });
    expectDone(turn);
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
    expect(turn.calls.map(call => call.name)).toEqual(["docx_read", "docx_edit"]);
    for (const call of turn.calls) {
      expect(JSON.parse(call.deltas.join(""))).toEqual(call.input);
      expect(call.result?.isError).not.toBe(true);
    }
    expect(bench.executions.map(execution => execution.context)).toEqual(
      turn.calls.map(call => ({ turnId: "turn-1", toolCallId: call.id }))
    );
    expect(turn.textDeltas).toBeGreaterThan(1);
    expect(turn.text).toContain('Done: replaced "two" with "2".');
    if (target.reasons) expect(turn.reasoning).toContain("I have the block ids.");
    else expect(turn.reasoning).toBe("");
    expect(turn.requests).toHaveLength(3);
    for (const request of turn.requests) {
      expect(request).toMatchObject({ path: endpointOf(target), model: target.model });
      if (target.provider === "openai") {
        expect(request.body).not.toHaveProperty("reasoning.effort");
        expect(request.body).not.toHaveProperty("reasoning_effort");
      }
      if (target.provider === "google") {
        expect(request.body).not.toHaveProperty("generationConfig.thinkingConfig.thinkingLevel");
      }
      if (target.harness === "google-adk") expect(request.system).toContain(SYSTEM);
      else expect(request.system).toBe(SYSTEM);
      expect(request.conversation[0]).toEqual({ role: "user", text: `${context}\n\n${prompt}` });
    }
    const usage = turn.events.filter(event => event.type === "usage");
    expect(usage).toHaveLength(3);
    expect(usage[0]!.inputTokens).toBeGreaterThan(0);
    expect(usage[0]!.outputTokens).toBeGreaterThan(0);
    expect(usage[1]!.inputTokens).toBeGreaterThan(usage[0]!.inputTokens);
    expect(usage[2]!.inputTokens).toBeGreaterThan(usage[1]!.inputTokens);
    expect(usage[2]!.outputTokens).toBeGreaterThan(usage[1]!.outputTokens);
  });

  it("streams a long tool input as the model writes it", async () => {
    const bench = await openBench(target);
    const turn = await bench.send('write 3 paragraphs after "Bravo"');

    expectDone(turn);
    const edit = turn.calls.find((call) => call.name === "docx_edit")!;
    const written = edit.deltas.join("");
    expect(JSON.parse(written)).toEqual(edit.input);
    if (target.streamsToolInput) {
      expect(edit.deltas.length).toBeGreaterThan(20);
    } else {
      // This provider hands over a tool call whole: one piece with all of it.
      expect(edit.deltas).toHaveLength(1);
    }
    // Where the text goes is known before the text arrives.
    expect(written.indexOf('"after"')).toBeGreaterThan(0);
    expect(written.indexOf('"after"')).toBeLessThan(written.indexOf('"paragraphs"'));

    const texts = bench.texts();
    expect(texts).toHaveLength(6);
    expect(texts.slice(0, 2)).toEqual(["Alpha one", "Bravo two"]);
    expect(texts[5]).toBe("Charlie three");
    for (const paragraph of texts.slice(2, 5)) {
      expect(paragraph.split(" ").length).toBeGreaterThanOrEqual(40);
    }
    expect(new Set(texts.slice(2, 5)).size).toBe(3);
  });

  it("makes the edits of a turn of several steps one undo step", async () => {
    const bench = await openBench(target);
    const turn = await bench.send(
      'write 2 paragraphs then replace "two" with "2" then replace "three" with "3"'
    );

    expectDone(turn);
    expect(turn.calls.map((call) => call.name)).toEqual([
      "docx_read",
      "docx_edit",
      "docx_edit",
      "docx_edit",
    ]);
    expect(turn.requests).toHaveLength(5);
    expect(bench.texts().slice(0, 3)).toEqual(["Alpha one", "Bravo 2", "Charlie 3"]);
    expect(bench.texts()).toHaveLength(5);

    expect(bench.store.undo()).toBe(true);
    expect(bench.texts()).toEqual(ORIGINAL);
    expect(bench.store.canUndo()).toBe(false);
  });

  it("preserves typographic quotes inside quoted document text", async () => {
    const bench = await openBench(target);
    const turn = await bench.send(
      'replace “one” with "a “first” item" then replace "a “first” item" with "“one”"'
    );
    expectDone(turn);
    expect(bench.texts()).toEqual(["Alpha “one”", "Bravo two", "Charlie three"]);
  });

  it("applies several edits sent in one call", async () => {
    const bench = await openBench(target);
    const turn = await bench.send(
      'replace "one" with "1" and insert "Delta four" after "Charlie" and heading "Alpha" 1'
    );

    expectDone(turn);
    expect(turn.calls.map((call) => call.name)).toEqual(["docx_read", "docx_edit"]);
    expect((turn.calls[1]!.input as { ops: unknown[] }).ops).toHaveLength(3);
    expect(bench.texts()).toEqual([
      "Alpha 1",
      "Bravo two",
      "Charlie three",
      "Delta four",
    ]);
  });

  it("runs every tool call of one reply and sends the results back together", async () => {
    const bench = await openBench(target);
    const turn = await bench.send(
      'replace "one" with "1" also replace "two" with "2" also delete "Charlie"'
    );

    // The mock, like the real APIs, rejects a request in which a call of the
    // reply before has no result. So "done" says the results all went back.
    expectDone(turn);
    expect(turn.calls.map((call) => call.name)).toEqual([
      "docx_read",
      "docx_edit",
      "docx_edit",
      "docx_edit",
    ]);
    expect(turn.requests).toHaveLength(3);
    expect(
      turn.requests[2]!.conversation.filter((message) => message.role === "tool")
    ).toHaveLength(4);
    expect(bench.texts()).toEqual(["Alpha 1", "Bravo 2"]);
    expect(bench.executions.map((execution) => execution.context)).toEqual(
      turn.calls.map((call) => ({ turnId: "turn-1", toolCallId: call.id }))
    );
  });

  it("gives the model a tool's error and lets the turn finish", async () => {
    const bench = await openBench(target);
    const turn = await bench.send("fail");

    expectDone(turn);
    const edit = turn.calls.find((call) => call.name === "docx_edit")!;
    expect(edit.result?.isError).toBe(true);
    expect(turn.text).toContain("The change could not be made: The edit was refused");
    // The model was told it was an error, in this provider's way of saying so.
    expect(turn.requests.at(-1)!.conversation.at(-1)).toMatchObject({
      role: "tool",
      name: "docx_edit",
      isError: true,
    });
    expect(bench.texts()).toEqual(ORIGINAL);
  });

  it.each(["garble", "misshape"])(
    "does not run a tool on input it cannot use (%s)",
    async (prompt) => {
      // `garble` is input that is not valid JSON, `misshape` valid JSON that
      // does not fit the tool's schema. Gemini's wire format has no room for
      // the first, so there both are the second.
      const bench = await openBench(target);
      const turn = await bench.send(prompt);

      // The call is given up, the model is told why, and the turn goes on.
      expect(turn.error).toBeUndefined();
      expect(turn.result).toEqual({ stopReason: "done" });
      const edit = turn.calls.find((call) => call.name === "docx_edit")!;
      expect(edit.abandoned).toBe(true);
      expect(edit.hasInput).toBe(false);
      expect(edit.deltas.length).toBeGreaterThan(0);
      expect(bench.executions.map((execution) => execution.name)).toEqual(["docx_read"]);
      const answer = turn.requests.at(-1)!.conversation.at(-1)!;
      expect(answer).toMatchObject({ role: "tool", name: "docx_edit", isError: true });
      expect(answer.text).toMatch(/JSON|ops/);
      expect(turn.text).toContain("The change could not be made:");
      expect(bench.texts()).toEqual(ORIGINAL);
    }
  );

  it("carries the conversation from one turn to the next, until it is reset", async () => {
    const bench = await openBench(target);
    expectDone(await bench.send('replace "two" with "2"'));
    const second = await bench.send('replace "three" with "3"');

    expectDone(second);
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie 3"]);
    // The second turn's requests open with the whole of the first turn.
    const sent = second.requests[0]!.conversation;
    expect(sent.map((message) => message.role)).toEqual([
      "user",
      "assistant",
      "tool",
      "assistant",
      "tool",
      "assistant",
      "user",
    ]);
    expect(sent[0]!.text).toBe('replace "two" with "2"');
    expect(sent[1]!.calls).toMatchObject([{ name: "docx_read", input: {} }]);
    expect(sent[2]!.text).toContain("Bravo two");
    expect(sent[3]!.calls).toMatchObject([{ name: "docx_edit" }]);
    expect(sent[4]!.text).toContain("Bravo 2");
    expect(sent[5]!.text).toBe('Done: replaced "two" with "2".');
    expect(sent[6]!.text).toBe('replace "three" with "3"');
    // What the provider wants back unchanged went back. The mock also rejects
    // a request whose reasoning or signatures are not the ones it gave out.
    const raw = JSON.stringify(second.requests[0]!.body);
    if (target.provider === "anthropic") {
      expect(raw).toContain('"type":"thinking"');
      expect(raw).toContain("mock-signature-");
    }
    if (target.provider === "google") {
      expect(raw).toContain('"thoughtSignature":"mock-signature-');
    }

    bench.conversation.reset();
    const third = await bench.send('replace "one" with "1"');
    expectDone(third);
    expect(third.requests[0]!.conversation).toEqual([
      { role: "user", text: 'replace "one" with "1"' },
    ]);
  });

  it("stops mid-reply when aborted, and the conversation goes on", async () => {
    const bench = await openBench(target);
    const stopped = await bench.send("long", {
      // Part-way through the long answer that follows the read.
      abortWhen: (events) =>
        events.some((event) => event.type === "tool-result") &&
        events.at(-1)?.type === "text" &&
        events.filter((event) => event.type === "text").length === 20,
    });

    expectAbortError(stopped.error);
    expect(stopped.result).toBeUndefined();
    expect(stopped.textDeltas).toBe(20);
    expect(stopped.calls.map((call) => call.name)).toEqual(["docx_read"]);
    expect(stopped.calls[0]!.result).toBeDefined();

    const next = await bench.send('replace "two" with "2"');
    expectDone(next);
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
    // The step that was complete is still there, the reply that was cut is not.
    expect(next.requests[0]!.conversation.map((message) => message.role)).toEqual([
      "user",
      "assistant",
      "tool",
      "user",
    ]);
  });

  it.each(["tool-input-delta", "tool-input"] as const)("abandons without executing on abort at %s", async phase => {
    const bench = await openBench(target);
    const pieces = target.streamsToolInput ? 4 : 1;
    const stopped = await bench.send("write 5 paragraphs", {
      abortWhen(events) {
        const last = events.at(-1);
        if (last?.type !== phase || toolOf(events, last.id) !== "docx_edit") return false;
        return phase === "tool-input" || inputPieces(events, "docx_edit") === pieces;
      },
    });
    expectAbortError(stopped.error);
    const edit = stopped.calls.find(call => call.name === "docx_edit")!;
    expect(edit).toMatchObject({ abandoned: true, hasInput: phase === "tool-input" });
    if (phase === "tool-input-delta") expect(edit.deltas).toHaveLength(pieces);
    expect(stopped.events.at(-1)).toEqual({ type: "tool-abandoned", id: edit.id });
    expect(bench.executions.map(execution => execution.name)).toEqual(["docx_read"]);
    expect(bench.texts()).toEqual(ORIGINAL);
    expectDone(await bench.send('replace "two" with "2"'));
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
  });

  it("lets a tool that has started finish when the turn is aborted, and reports its result", async () => {
    const bench = await openBench(target);
    const stopped = await bench.send('replace "two" with "2"', {
      abortDuringTool: "docx_edit",
    });

    // The edit happened, so it is reported as having happened.
    expectAbortError(stopped.error);
    const edit = stopped.calls.find((call) => call.name === "docx_edit")!;
    expect(edit.abandoned).toBe(false);
    expect(edit.result).toBeDefined();
    expect(edit.result!.isError).not.toBe(true);
    expect(stopped.events.at(-1)).toEqual({
      type: "tool-result",
      id: edit.id,
      result: edit.result,
    });
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);

    const next = await bench.send('replace "three" with "3"');
    expectDone(next);
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie 3"]);
  });

  it("reports a reply cut off at the output limit, and does not run its tool call", async () => {
    const bench = await openBench(target);
    const turn = await bench.send("cut off");

    expect(turn.error).toBeUndefined();
    expect(turn.result).toEqual({ stopReason: "length" });
    // The model is not called again after a reply that was cut off.
    expect(turn.requests).toHaveLength(2);
    const edit = turn.calls.find((call) => call.name === "docx_edit");
    if (target.streamsToolInput) {
      expect(edit).toBeDefined();
      expect(edit!.abandoned).toBe(true);
      expect(edit!.hasInput).toBe(false);
      expect(edit!.deltas.length).toBeGreaterThan(5);
    } else {
      // A provider that sends tool calls whole never shows half of one.
      expect(edit).toBeUndefined();
    }
    expect(bench.executions.map((execution) => execution.name)).toEqual(["docx_read"]);
    expect(bench.texts()).toEqual(ORIGINAL);

    const next = await bench.send('replace "two" with "2"');
    expectDone(next);
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
  });

  it.each([
    // The connection is cut.
    { prompt: "drop", kind: "network" as const, says: "" },
    // The response ends early, without an error.
    { prompt: "stop short", kind: "network" as const, says: "" },
    // The provider reports a failure in the middle of the stream.
    { prompt: "overload", kind: "provider" as const, says: "Overloaded" },
    // The same, as a response that ends as failed where the API has such a thing.
    { prompt: "give up", kind: "provider" as const, says: "had an error" },
  ])(
    "fails with a $kind error when the reply breaks off ($prompt), and recovers",
    async ({ prompt, kind, says }) => {
      const bench = await openBench(target);
      const turn = await bench.send(prompt);

      expect(expectHarnessError(turn.error, kind).message).toContain(says);
      // The read, then the reply that broke off, and no model call after it.
      expect(turn.requests).toHaveLength(2);
      const edit = turn.calls.find((call) => call.name === "docx_edit");
      if (target.streamsToolInput) {
        expect(edit).toBeDefined();
        expect(edit!.abandoned).toBe(true);
        expect(edit!.hasInput).toBe(false);
      } else {
        expect(edit).toBeUndefined();
      }
      expect(bench.executions.map((execution) => execution.name)).toEqual(["docx_read"]);
      expect(bench.texts()).toEqual(ORIGINAL);

      const next = await bench.send('replace "two" with "2"');
      expectDone(next);
      expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
      // The step before the failure is kept, the reply that broke off is not.
      expect(next.requests[0]!.conversation.map((message) => message.role)).toEqual([
        "user",
        "assistant",
        "tool",
        "user",
      ]);
    }
  );

  it.each(["refuse", "decline"])("keeps a refused reply out of the conversation (%s)", async prompt => {
    const bench = await openBench(target);
    const turn = await bench.send(prompt);
    expect(turn.error).toBeUndefined();
    expect(turn.result).toEqual({ stopReason: "refused" });
    if (prompt === "decline") expect(turn.text).toContain("I can't help with that.");
    expect(turn.requests).toHaveLength(2);
    expect(bench.texts()).toEqual(ORIGINAL);
    await expectFreshStart(bench);
  });

  it("stops at the step limit", async () => {
    const bench = await openBench(target);
    const turn = await bench.send(
      'replace "two" with "2" then replace "three" with "3"',
      { maxSteps: 2 }
    );

    expect(turn.error).toBeUndefined();
    expect(turn.result).toEqual({ stopReason: "max-steps" });
    expect(turn.requests).toHaveLength(2);
    // The tools the last allowed model call asked for were still run.
    expect(turn.calls.map((call) => call.name)).toEqual(["docx_read", "docx_edit"]);
    expect(turn.calls.every((call) => call.result !== undefined)).toBe(true);
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);

    const next = await bench.send('replace "one" with "1"');
    expectDone(next);
    expect(bench.texts()).toEqual(["Alpha 1", "Bravo 2", "Charlie three"]);
  });

  it("rejects a bad API key as an auth error, and works again with a good one", async () => {
    const bench = await openBench(target);
    const refused = await bench.send('replace "two" with "2"', { apiKey: "bad-key" });

    const error = expectHarnessError(refused.error, "auth");
    expect(error.status).toBe(401);
    expect(error.message).toContain("The API key is not valid");
    expect(refused.events).toEqual([]);
    expect(bench.texts()).toEqual(ORIGINAL);

    await expectFreshStart(bench);
  });

  it("says what kind of failure the provider reported", async () => {
    const bench = await openBench(target);

    const limited = await bench.send("long", { apiKey: "rate-limited-key" });
    expect(expectHarnessError(limited.error, "rate-limit").status).toBe(429);

    const overloaded = await bench.send("long", { apiKey: "overloaded-key" });
    expectHarnessError(overloaded.error, "provider");

    const unknown = await bench.send("long", { model: "no-such-model" });
    const error = expectHarnessError(unknown.error, "bad-request");
    expect(error.status).toBe(404);
    expect(error.message).toContain("no-such-model");

    // No key, and no custom address that might do without one.
    const blank = await bench.send("long", { apiKey: "  ", baseURL: "" });
    expectHarnessError(blank.error, "auth");

    await expectFreshStart(bench);
  });
});

describe("agent harness: the API address", () => {
  const anthropic = TARGETS.filter(target => target.provider === "anthropic");

  it.each(["", "/", "/v1", "/v1/", "/gateway/anthropic", "/gateway/anthropic/v1/"])(
    "normalizes the Anthropic address suffix %j in both harnesses", async ending => {
      const path = ending.startsWith("/gateway") ? "/gateway/anthropic/v1/messages" : "/v1/messages";
      for (const target of anthropic) {
        const bench = await openBench(target);
        const turn = await bench.send("long", { baseURL: server.url + ending });
        expectDone(turn);
        expect(turn.requests.map(request => request.path)).toEqual([path, path]);
      }
    }
  );

  it.each(ALL_TARGETS)("ignores a slash at the end of the address: $name", async (target) => {
    const bench = await openBench(target);
    const turn = await bench.send("long", {
      baseURL: `${addressOf(target.provider, server.url)}/`,
    });
    expectDone(turn);
    expect(turn.requests.map((request) => request.path)).toEqual([
      endpointOf(target),
      endpointOf(target),
    ]);
  });
});

describe("agent harness: a server that cannot be reached", () => {
  // The SDKs try again before they give up, the AI SDK for six seconds, so
  // the harnesses are all tried at once.
  it("is a network error in every harness", async () => {
    const port = await closedPort();
    const errors = await Promise.all(
      ALL_TARGETS.map(async (target) => {
        const bench = await openBench(target);
        const turn = await bench.send("long", {
          baseURL: addressOf(target.provider, `http://127.0.0.1:${port}`),
        });
        return turn.error;
      })
    );
    for (const error of errors) {
      expectHarnessError(error, "network");
    }
  }, 30000);
});

describe("agent harness: openai-sdk with a server that streams its reasoning", () => {
  it("reports the reasoning", async () => {
    const bench = await openBench({ ...TARGETS[1]!, model: "mock-reasoner" });
    const turn = await bench.send('replace "two" with "2"');

    expectDone(turn);
    expect(turn.reasoning).toContain("I have the block ids.");
  });
});

describe("agent harness: which of OpenAI's APIs is spoken", () => {
  const config = (extra: Partial<AgentModelConfig> = {}): AgentModelConfig => ({
    harness: "openai-sdk",
    provider: "openai",
    model: "gpt-mock",
    apiKey: "test-key",
    ...extra,
  });
  const gateway = "https://gateway.example/v1";

  it("is decided by the address when the settings name none", () => {
    // OpenAI's own address: Responses, which its current models need for tools.
    expect(openaiApiOf(config())).toBe("responses");
    expect(openaiApiOf(config({ baseURL: "" }))).toBe("responses");
    expect(openaiApiOf(config({ baseURL: "  " }))).toBe("responses");
    // A custom address: Chat Completions, which is what compatible servers have.
    expect(openaiApiOf(config({ baseURL: gateway }))).toBe("chat");
    expect(openaiApiOf(config({ baseURL: "http://127.0.0.1:8787/v1/" }))).toBe("chat");
    // The harness makes no difference.
    expect(openaiApiOf(config({ harness: "ai-sdk" }))).toBe("responses");
    expect(openaiApiOf(config({ harness: "ai-sdk", baseURL: gateway }))).toBe("chat");
  });

  it("is the one the settings name when they name one", () => {
    expect(openaiApiOf(config({ openaiApi: "chat" }))).toBe("chat");
    expect(openaiApiOf(config({ openaiApi: "responses" }))).toBe("responses");
    expect(openaiApiOf(config({ openaiApi: "chat", baseURL: gateway }))).toBe("chat");
    expect(openaiApiOf(config({ openaiApi: "responses", baseURL: gateway }))).toBe("responses");
    // Anything else is no choice, and the address decides.
    const unknown = "automatic" as AgentOpenAIApi;
    expect(openaiApiOf(config({ openaiApi: unknown }))).toBe("responses");
    expect(openaiApiOf(config({ openaiApi: unknown, baseURL: gateway }))).toBe("chat");
  });

  it.each(OPENAI_TARGETS)(
    "$name speaks Chat Completions to a custom address, unless the settings say Responses",
    async (target) => {
      const bench = await openBench(target);
      const paths = async (openaiApi?: AgentOpenAIApi): Promise<string[]> => {
        bench.conversation.reset();
        const turn = await bench.send("long", openaiApi ? { openaiApi } : {});
        expectDone(turn);
        return turn.requests.map((request) => request.path);
      };

      expect(await paths()).toEqual(["/v1/chat/completions", "/v1/chat/completions"]);
      expect(await paths("responses")).toEqual(["/v1/responses", "/v1/responses"]);
      expect(await paths("chat")).toEqual(["/v1/chat/completions", "/v1/chat/completions"]);
    }
  );

  describe("with no custom address", () => {
    // The clients then go to api.openai.com. Their requests are caught on the
    // way out and handed to the mock, so that where they were going can be
    // seen, and nothing leaves this machine.
    let asked: string[];

    beforeEach(() => {
      asked = [];
      const realFetch = globalThis.fetch;
      vi.stubGlobal("fetch", async (input: RequestInfo | URL, init?: RequestInit) => {
        if (input instanceof Request) {
          throw new Error("A client made its request in a way this test does not catch.");
        }
        const url = new URL(String(input));
        if (url.origin === server.url) {
          return realFetch(input, init);
        }
        asked.push(`${url.origin}${url.pathname}`);
        if (url.origin !== "https://api.openai.com") {
          throw new Error(`A request was on its way to ${url.origin}.`);
        }
        return realFetch(`${server.url}${url.pathname}${url.search}`, init);
      });
    });

    afterEach(() => {
      vi.unstubAllGlobals();
    });

    it.each(OPENAI_TARGETS)("$name speaks Responses", async (target) => {
      const bench = await openBench(target);
      const turn = await bench.send('replace "two" with "2"', { baseURL: "" });

      expectDone(turn);
      expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
      const there = "https://api.openai.com/v1/responses";
      expect(asked).toEqual([there, there, there]);
      expect(turn.requests.map((request) => request.api)).toEqual([
        "openai-responses",
        "openai-responses",
        "openai-responses",
      ]);
    });

    it.each(OPENAI_TARGETS)(
      "$name speaks Chat Completions when the settings say so",
      async (target) => {
        const bench = await openBench(target);
        const turn = await bench.send('replace "two" with "2"', {
          baseURL: "",
          openaiApi: "chat",
        });

        expectDone(turn);
        const there = "https://api.openai.com/v1/chat/completions";
        expect(asked).toEqual([there, there, there]);
      }
    );
  });
});

/** What kind of thing an item of a Responses request's input is. */
function kindOf(item: Record<string, unknown>): string {
  return String(item.type === "message" || item.type === undefined ? item.role : item.type);
}

/** The kinds of the items of a conversation, without the system prompt. */
function kindsOf(body: ResponsesBody): string[] {
  return body.input
    .map(kindOf)
    .filter((kind) => kind !== "system" && kind !== "developer");
}

describe("agent harness: a reasoning model over Responses", () => {
  // The mock takes an id with "reason" in it for a reasoning model, and the
  // harnesses take a GPT of the fifth generation or later for one.
  const REASONER = "gpt-9-reasoner";
  const STEP = ["reasoning", "assistant", "function_call", "function_call_output"];

  it.each(RESPONSES_TARGETS)(
    "$name shows the summaries, and hands the reasoning back encrypted",
    async (target) => {
      const bench = await openBench({ ...target, model: REASONER });
      const turn = await bench.send('replace "two" with "2"');

      expectDone(turn);
      expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
      // The parts of one summary are paragraphs.
      expect(turn.reasoning).toContain(
        "The user wants something done with the document.\n\nI need its blocks and their ids before anything else."
      );
      expect(turn.reasoning).toContain("I have the block ids.\n\nNext is the edit itself.");
      // And no stretch of reasoning opens with an empty one.
      turn.events.forEach((event, index) => {
        if (event.type === "reasoning" && turn.events[index - 1]?.type !== "reasoning") {
          expect(event.delta.startsWith("\n")).toBe(false);
        }
      });

      const bodies = turn.requests.map((request) => request.body as ResponsesBody);
      expect(bodies).toHaveLength(3);
      for (const body of bodies) {
        // Nothing is kept on the server, so nothing refers to anything kept there.
        expect(body.store).toBe(false);
        expect(body.previous_response_id).toBeUndefined();
        expect(body.input.some((item) => item.type === "item_reference")).toBe(false);
        expect(body.include).toEqual(["reasoning.encrypted_content"]);
        expect(body.reasoning).toEqual({ summary: "auto", effort: "low" });
      }
      // Each reply's reasoning goes back in front of the call it led to. The
      // mock rejects a call without it, and reasoning that is not whole.
      expect(kindsOf(bodies[2]!)).toEqual(["user", ...STEP, ...STEP]);
      for (const item of bodies[2]!.input) {
        if (item.type === "reasoning") {
          expect(item.encrypted_content).toMatch(/^mock-encrypted-[0-9a-f]{6,}$/);
        }
      }

      // The next turn still has all of it.
      const next = await bench.send('replace "three" with "3"');
      expectDone(next);
      expect(kindsOf(next.requests[0]!.body as ResponsesBody)).toEqual([
        "user",
        ...STEP,
        ...STEP,
        "reasoning",
        "assistant",
        "user",
      ]);
      expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie 3"]);
    }
  );

  it.each(RESPONSES_TARGETS)(
    "$name goes on without summaries for an organization that may not have them",
    async (target) => {
      const bench = await openBench({ ...target, model: REASONER });
      const turn = await bench.send('replace "two" with "2"', { apiKey: "unverified-key" });

      expectDone(turn);
      expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
      expect(turn.reasoning).toBe("");
      // Asked for once, turned down once, and not asked for again.
      expect(turn.rejections.map((rejection) => rejection.status)).toEqual([400]);
      expect(turn.rejections[0]!.message).toContain("reasoning summaries");
      const bodies = turn.requests.map((request) => request.body as ResponsesBody);
      expect(bodies).toHaveLength(3);
      for (const body of bodies) {
        expect(body.reasoning).toEqual({ effort: "low" });
        // The reasoning itself still goes back and forth.
        expect(body.include).toEqual(["reasoning.encrypted_content"]);
      }
      expect(kindsOf(bodies[1]!)).toEqual(["user", ...STEP]);

      const next = await bench.send('replace "three" with "3"', { apiKey: "unverified-key" });
      expectDone(next);
      expect(next.rejections).toEqual([]);
    }
  );

  it.each(RESPONSES_TARGETS)(
    "$name does without the reasoning of a server that does not hand it out",
    async (target) => {
      // The mock's "bare" model gives its reasoning items no encrypted
      // content. Nothing is stored, so such an item is an id that leads
      // nowhere, and the mock rejects it if it is sent back.
      const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
      try {
        const bench = await openBench({ ...target, model: "gpt-9-reasoner-bare" });
        const turn = await bench.send('replace "two" with "2"');

        expectDone(turn);
        expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
        // The summaries are shown all the same.
        expect(turn.reasoning).toContain("I have the block ids.");
        // What goes back is text, calls and results, with no ids of the
        // responses they came in.
        const last = turn.requests[2]!.body as ResponsesBody;
        expect(kindsOf(last)).toEqual([
          "user",
          "assistant",
          "function_call",
          "function_call_output",
          "assistant",
          "function_call",
          "function_call_output",
        ]);
        expect(last.input.filter((item) => item.id !== undefined)).toEqual([]);

        const next = await bench.send('replace "three" with "3"');
        expectDone(next);
      } finally {
        warn.mockRestore();
      }
    }
  );

  it("openai-sdk asks a model that takes no reasoning settings for none of them", async () => {
    // By its id the harness takes this model for one that reasons. The mock's
    // model says otherwise, with a 400 for what it was asked.
    const target = RESPONSES_TARGETS.find((candidate) => candidate.harness === "openai-sdk")!;
    const bench = await openBench({ ...target, model: "gpt-9-plain" });
    const turn = await bench.send('replace "two" with "2"');

    expectDone(turn);
    expect(turn.rejections.map((rejection) => rejection.status)).toEqual([400]);
    const bodies = turn.requests.map((request) => request.body as ResponsesBody);
    expect(bodies).toHaveLength(3);
    for (const body of bodies) {
      expect(body.include).toBeUndefined();
      expect(body.reasoning).toBeUndefined();
    }

    const next = await bench.send('replace "three" with "3"');
    expectDone(next);
    expect(next.rejections).toEqual([]);
  });
});

describe("agent harness: openai-sdk over Responses, what goes over the wire", () => {
  const target = RESPONSES_TARGETS.find((candidate) => candidate.harness === "openai-sdk")!;

  it.each(RESPONSES_TARGETS)("$name sends schemas intact and disables storage", async transport => {
    const bench = await openBench(transport);
    const prompt = 'replace "two" with "2"';
    const turn = await bench.send(prompt);
    expectDone(turn);
    const [first, second] = turn.requests.map(request => request.body as ResponsesBody);
    const direct = transport.harness === "openai-sdk";
    const fields = ["input", "model", "store", "stream", "tools", direct ? "instructions" : "tool_choice"];
    expect(Object.keys(first!).sort()).toEqual(fields.sort());
    expect(first!.store).toBe(false);
    const { tools } = createDocxTools(createDocxSession(bench.store));
    expect(first!.tools).toEqual(tools.map(tool => ({
      type: "function", name: tool.name, description: tool.description,
      parameters: tool.inputSchema, strict: false,
    })));
    if (direct) {
      expect(first!.instructions).toBe(SYSTEM);
      expect(first!.input).toEqual([{ role: "user", content: prompt }]);
      expect(second!.input).toMatchObject([
        { role: "user", content: prompt },
        { type: "message", id: expect.stringMatching(/^msg_/), role: "assistant", status: "completed" },
        { type: "function_call", id: expect.stringMatching(/^fc_/), name: "docx_read", status: "completed", arguments: "{}" },
        { type: "function_call_output", call_id: second!.input[2]!.call_id, output: expect.stringContaining("Bravo two") },
      ]);
    }
  });

  it("keeps what there is of a reply that was cut off as plain text and a plain call", async () => {
    const bench = await openBench(target);
    expect((await bench.send("cut off")).result).toEqual({ stopReason: "length" });

    const next = await bench.send('replace "two" with "2"');
    expectDone(next);
    const input = (next.requests[0]!.body as ResponsesBody).input;
    expect(input.slice(-4)).toEqual([
      { role: "assistant", content: "Writing that now." },
      // What had arrived of the arguments was not JSON yet.
      { type: "function_call", call_id: expect.any(String), name: "docx_edit", arguments: "{}" },
      {
        type: "function_call_output",
        call_id: input.at(-3)!.call_id,
        output: expect.stringMatching(/^Error: docx_edit was not run: the reply was cut off/),
      },
      { role: "user", content: 'replace "two" with "2"' },
    ]);
  });
});

describe("agent harness: a conversation that changes API half-way", () => {
  const TURN = ["user", "assistant", "tool", "assistant", "tool", "assistant"];

  it.each(OPENAI_TARGETS)("$name keeps its history", async (target) => {
    const bench = await openBench(target);
    expectDone(await bench.send('replace "two" with "2"'));

    const second = await bench.send('replace "three" with "3"', { openaiApi: "responses" });
    expectDone(second);
    expect(second.requests[0]!.path).toBe("/v1/responses");
    const sent = second.requests[0]!.conversation;
    expect(sent.map((message) => message.role)).toEqual([...TURN, "user"]);
    expect(sent[1]!.calls).toMatchObject([{ name: "docx_read", input: {} }]);
    expect(sent[2]!.text).toContain("Bravo two");
    expect(sent[3]!.calls).toMatchObject([{ name: "docx_edit" }]);
    expect(sent[5]!.text).toBe('Done: replaced "two" with "2".');

    const third = await bench.send('replace "one" with "1"', { openaiApi: "chat" });
    expectDone(third);
    expect(third.requests[0]!.path).toBe("/v1/chat/completions");
    const sentBack = third.requests[0]!.conversation;
    expect(sentBack.map((message) => message.role)).toEqual([...TURN, ...TURN, "user"]);
    expect(sentBack[9]!.calls).toMatchObject([{ name: "docx_edit" }]);
    expect(sentBack[11]!.text).toBe('Done: replaced "three" with "3".');
    expect(bench.texts()).toEqual(["Alpha 1", "Bravo 2", "Charlie 3"]);
  });

  it("openai-sdk leaves a model's reasoning behind when it goes over to Chat Completions", async () => {
    const target = RESPONSES_TARGETS.find((candidate) => candidate.harness === "openai-sdk")!;
    const bench = await openBench({ ...target, model: "gpt-9-reasoner" });
    expectDone(await bench.send('replace "two" with "2"'));

    const next = await bench.send('replace "three" with "3"', {
      openaiApi: "chat",
      model: "gpt-mock",
    });
    expectDone(next);
    expect(next.requests[0]!.conversation.map((message) => message.role)).toEqual([
      ...TURN,
      "user",
    ]);
    expect(JSON.stringify(next.requests[0]!.body)).not.toContain("encrypted");
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie 3"]);
  });
});

describe("agent harness: an OpenAI model that takes no tools over Chat Completions", () => {
  it.each(OPENAI_TARGETS)("$name recovers from a model requiring the Responses API", async target => {
    const bench = await openBench({ ...target, model: "gpt-6.2-sol" });
    const prompt = 'replace "two" with "2"';
    const turn = await bench.send(prompt);
    const error = expectHarnessError(turn.error, "bad-request");
    expect(error.message).toContain("gpt-6.2-sol");
    expect(error.message).toContain("Responses API");
    if (target.harness === "openai-sdk") {
      expect(error.status).toBe(400);
      expect(turn.rejections.map(rejection => rejection.path)).toEqual(["/v1/chat/completions"]);
    } else {
      expect(error.message).toContain("Chat Completions");
      expect(turn.requests).toHaveLength(0);
      expect(turn.rejections).toHaveLength(0);
    }
    expect(turn.events).toEqual([]);
    expect(bench.texts()).toEqual(ORIGINAL);

    const next = await bench.send(prompt, { openaiApi: "responses" });
    expectDone(next);
    expect(next.requests.map(request => request.path)).toEqual(Array(3).fill("/v1/responses"));
    expect(next.requests[0]!.conversation).toHaveLength(1);
    expect(bench.texts()).toEqual(["Alpha one", "Bravo 2", "Charlie three"]);
  });

  it.each([...OPENAI_TARGETS, target("langchain", "openai")])(
    "$name uses the lowest compatible tool setting over Chat Completions",
    async (target) => {
      for (const [model, effort] of [["gpt-6-luna", "none"], ["gpt-6.1-terra", "none"], ["gpt-5-mini", "low"]] as const) {
        const bench = await openBench({ ...target, model });
        const turn = await bench.send('replace "two" with "2"');
        expectDone(turn);
        for (const { body } of turn.requests) {
          expect(body).toMatchObject({ reasoning_effort: effort });
        }
      }
    }
  );
});

describe("loadHarness", () => {
  it("rejects an id it does not know", async () => {
    await expect(loadHarness("unknown-sdk" as AgentHarnessId)).rejects.toBeInstanceOf(
      AgentHarnessError
    );
  });
});
