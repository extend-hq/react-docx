import type {
  AgentTool,
  AgentToolCallContext,
  AgentToolResult,
} from "@extend-ai/react-docx-agent";

/**
 * The seam between the chat panel and the code that talks to a model.
 *
 * A harness is one way of running the model's tool loop: the Vercel AI SDK,
 * Anthropic's SDK, OpenAI's SDK. Each takes the same harness-neutral tools
 * and reports the same events, so the panel does not know which one is
 * running. That is the point the playground is making: the document tools
 * plug into whatever an app already uses.
 */

export type AgentHarnessId = "ai-sdk" | "anthropic-sdk" | "openai-sdk";

export type AgentProviderId = "anthropic" | "openai" | "google";

/** OpenAI's two APIs for talking to a model. */
export type AgentOpenAIApi = "responses" | "chat";

export interface AgentModelConfig {
  harness: AgentHarnessId;
  provider: AgentProviderId;
  /** The provider's model id, exactly as its API takes it. */
  model: string;
  /** The user's own key. Sent to the provider and nowhere else. */
  apiKey: string;
  /**
   * Replaces the provider's API address: a proxy, a gateway, or a local test
   * server. Left out, the provider's own address is used.
   */
  baseURL?: string;
  /**
   * For the OpenAI provider only: which of its APIs to speak. Left out, the
   * address decides. OpenAI's own address gets Responses, the only API over
   * which its current models take tool calls. A custom address gets Chat
   * Completions, which is what compatible servers and gateways implement.
   */
  openaiApi?: AgentOpenAIApi;
}

export interface AgentTurnRequest {
  config: AgentModelConfig;
  /** The system prompt. The same for every turn of a conversation. */
  system: string;
  /** What the user typed. */
  prompt: string;
  /**
   * What the user is looking at right now (their selection, the blocks on
   * screen), already written out for the model. Belongs to this turn only: it
   * goes in front of the prompt in the user message, never in the system
   * prompt, so that the system prompt stays the same from turn to turn.
   */
  context?: string;
  tools: readonly AgentTool[];
  /**
   * Passed to every tool's `execute`, in an `AgentToolCall`, so that all the
   * edits of one turn undo together.
   */
  turnId: string;
  /** Model calls allowed in one turn before it is stopped. Default 24. */
  maxSteps?: number;
  signal: AbortSignal;
  onEvent(event: AgentTurnEvent): void;
}

/**
 * What a harness passes to a tool's `execute` as its second argument: the turn
 * the call belongs to, and the id the call's events carry. The id is what lets
 * a tool that has been following its own input as it streamed (see
 * `tool-input-delta`) know which call is now being run.
 */
export interface AgentToolCall extends AgentToolCallContext {
  turnId: string;
  toolCallId: string;
}

/**
 * What happens during a turn, in the order it happens. For one tool call the
 * order is always `tool-start`, any number of `tool-input-delta`, `tool-input`,
 * `tool-result`, all with the same id.
 *
 * A call that will never run ends with `tool-abandoned` instead, as soon as
 * that is certain: while its input is still arriving (the turn was stopped,
 * the provider failed, the reply was cut off), or after `tool-input`, when the
 * turn is stopped before the tool has begun. A tool that has begun always
 * ends with `tool-result`, also in a turn that was stopped meanwhile, because
 * what it did to the document has happened.
 */
export type AgentTurnEvent =
  /** More of the model's reply. */
  | { type: "text"; delta: string }
  /** More of the model's reasoning, where the provider shows any. */
  | { type: "reasoning"; delta: string }
  /** The model has begun a tool call. Its input may still be arriving. */
  | { type: "tool-start"; id: string; name: string }
  /**
   * The next piece of the tool call's input, as the model writes it: raw JSON
   * text. All the pieces of a call, joined, are the JSON its complete input is
   * parsed from. A provider that does not stream tool input sends none, or one
   * piece with all of it.
   */
  | { type: "tool-input-delta"; id: string; delta: string }
  /** The tool call's complete input, parsed. The tool runs next. */
  | { type: "tool-input"; id: string; input: unknown }
  /**
   * The call will never run. Anything done while following its input is to
   * be taken back.
   */
  | { type: "tool-abandoned"; id: string }
  | { type: "tool-result"; id: string; result: AgentToolResult }
  /** Tokens used so far in this turn, summed over its model calls. */
  | { type: "usage"; inputTokens: number; outputTokens: number };

export type AgentStopReason =
  /** The model finished its reply. */
  | "done"
  /** `maxSteps` model calls were made and the model still wanted more. */
  | "max-steps"
  /** The provider's safety systems declined the request. */
  | "refused"
  /** The reply hit the output limit and was cut off. */
  | "length";

export interface AgentTurnResult {
  stopReason: AgentStopReason;
}

export type AgentErrorKind =
  /** The key is missing, wrong or not allowed to use this model. */
  | "auth"
  | "rate-limit"
  /** The provider rejected the request, such as an unknown model id. */
  | "bad-request"
  /** The request never reached the provider, or the connection dropped. */
  | "network"
  /** The provider had a problem of its own (a 5xx). */
  | "provider"
  | "other";

/** What `send` rejects with, except when the turn was aborted. */
export class AgentHarnessError extends Error {
  readonly kind: AgentErrorKind;
  readonly status?: number;

  constructor(kind: AgentErrorKind, message: string, status?: number) {
    super(message);
    this.name = "AgentHarnessError";
    this.kind = kind;
    this.status = status;
  }
}

/**
 * One conversation with a model. It keeps the history in the harness's own
 * format, so nothing is lost between turns that the provider wants back
 * unchanged, such as reasoning blocks.
 */
export interface AgentConversation {
  /**
   * Runs one user turn to its end: model calls and tool calls, until the model
   * stops asking for tools.
   *
   * Rejects with an `AgentHarnessError` when the provider fails, and with the
   * signal's own abort error (a `DOMException` named "AbortError") when
   * `signal` is aborted. Either way the conversation stays usable: `send` can
   * be called again, and no tool call is left in the history without its
   * result.
   */
  send(request: AgentTurnRequest): Promise<AgentTurnResult>;
  /** Forgets everything said so far. */
  reset(): void;
}

/** What each file in `./harness` exports. */
export interface AgentHarnessModule {
  createConversation(): AgentConversation;
}
