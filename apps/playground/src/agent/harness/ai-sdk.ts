/**
 * The Vercel AI SDK harness. Here the SDK runs the tool loop itself:
 * `streamText` calls the model, runs the tools it asks for and calls it
 * again, and this file reads the stream of what happens and reports it.
 *
 * It is the one harness that speaks to all three providers. Each provider
 * package is imported only when that provider is chosen.
 *
 * The history is the SDK's model messages: the user's, and the response
 * messages of each step as the SDK returned them, which carry what a provider
 * wants back unchanged (reasoning and its signatures).
 *
 * OpenAI is spoken to over the API that `openaiApiOf` in ./shared names. Over
 * the Responses API nothing is kept on OpenAI's servers (`store: false`): the
 * provider package then sends the whole history with every call, and asks a
 * reasoning model for its reasoning in encrypted form so that it can be
 * handed back.
 */

import {
  APICallError,
  RetryError,
  StreamProviderError,
  UnsupportedFunctionalityError,
  dynamicTool,
  isStepCount,
  jsonSchema,
  streamText,
} from "ai";
import type {
  FinishReason,
  JSONSchema7,
  LanguageModel,
  ModelMessage,
  StopCondition,
  ToolSet,
} from "ai";
import type { AgentToolResult } from "@extend-ai/react-docx-agent";

import { AgentHarnessError } from "../types";
import type {
  AgentConversation,
  AgentErrorKind,
  AgentModelConfig,
  AgentProviderId,
  AgentTurnRequest,
  AgentTurnResult,
} from "../types";
import {
  BrokenStreamError,
  CUT_OFF,
  ReasoningEvents,
  STOPPED_FIRST,
  ToolCallEvents,
  TurnUsage,
  abortError,
  anthropicBaseURLOf,
  apiKeyOf,
  baseURLOf,
  busyError,
  causeText,
  errorText,
  harnessError,
  hasServerFallback,
  incompleteReplyError,
  isRecord,
  kindForStatus,
  maxStepsOf,
  notRunResult,
  openaiApiOf,
  readStream,
  refusesReasoningSummary,
  runParsedToolCall,
  schemaProblem,
  takesAdaptiveThinking,
  throwIfAborted,
  toolResultText,
  userText,
} from "./shared";

type StreamTextOptions = Parameters<typeof streamText>[0];
type ProviderOptions = NonNullable<StreamTextOptions["providerOptions"]>;
type WarningListener = NonNullable<StreamTextOptions["onWarning"]>;

/** The same output limit the Anthropic SDK harness asks for. */
const ANTHROPIC_MAX_OUTPUT_TOKENS = 64000;

class AiSdkConversation implements AgentConversation {
  private history: ModelMessage[] = [];
  private running = false;
  /**
   * OpenAI turned down a request for reasoning summaries, which it only
   * gives to verified organizations. They are not asked for again.
   */
  private skipReasoningSummary = false;

  reset(): void {
    this.history = [];
  }

  async send(request: AgentTurnRequest): Promise<AgentTurnResult> {
    if (this.running) {
      throw busyError();
    }
    this.running = true;
    try {
      throwIfAborted(request.signal);
      const model = await languageModel(request.config);
      const before = this.history.length;
      try {
        return await this.turn(request, model);
      } catch (error) {
        if (
          this.skipReasoningSummary ||
          this.history.length !== before ||
          !isReasoningSummaryRefusal(error)
        ) {
          throw error;
        }
        // Nothing of the turn has happened yet: its first request was
        // rejected. It is made again without the summaries.
        this.skipReasoningSummary = true;
        return await this.turn(request, model);
      }
    } catch (error) {
      throw request.signal.aborted
        ? abortError(request.signal)
        : toHarnessError(request.config.provider, error);
    } finally {
      this.running = false;
    }
  }

  private async turn(
    request: AgentTurnRequest,
    model: LanguageModel
  ): Promise<AgentTurnResult> {
    const events = new ToolCallEvents(request);
    const reasoning = new ReasoningEvents(request);
    const gates = new ToolGates();
    const running = new Set<Promise<unknown>>();
    const usage = new TurnUsage(request);
    const userMessage: ModelMessage = {
      role: "user",
      content: userText(request),
    };
    // The response messages of the steps that ran to their end.
    const completed: ModelMessage[] = [];
    let finishReason: FinishReason | undefined;
    let stoppedAtLimit = false;
    let failure: unknown;

    try {
      const result = streamText({
        model,
        ...(request.system ? { instructions: request.system } : {}),
        messages: [...this.history, userMessage],
        tools: toolSet(request, events, gates, running),
        stopWhen: [
          isStepCount(maxStepsOf(request)),
          brokeOff,
          // `onError` below has been called by the time the SDK asks.
          () => failure !== undefined,
        ],
        // One tool at a time, in the order the model asked for them.
        toolCallConcurrency: 1,
        abortSignal: request.signal,
        ...(request.config.provider === "anthropic"
          ? { maxOutputTokens: ANTHROPIC_MAX_OUTPUT_TOKENS }
          : {}),
        providerOptions: providerOptionsFor(
          request.config,
          this.skipReasoningSummary
        ),
        onStepEnd: (step) => {
          // A step that broke off has no place in the history.
          if (step.finishReason !== "error" && step.finishReason !== "interrupted") {
            completed.push(...step.response.messages);
          }
        },
        // The SDK reports a failure here before it decides whether to call
        // the model again, which is what stops it from doing so. Without a
        // listener it would also print the failure to the console.
        onError: ({ error }) => {
          failure ??= error;
        },
        onWarning: reportWarnings,
      });

      let failed = false;
      for await (const part of readStream(result.stream)) {
        // Parts already read keep coming after an abort, and the SDK can go
        // on after a failure. Neither is wanted.
        if (request.signal.aborted || failed) {
          break;
        }
        switch (part.type) {
          case "text-delta":
            if (part.text) {
              reasoning.interrupted();
              request.onEvent({ type: "text", delta: part.text });
            }
            break;
          case "reasoning-start":
            reasoning.part();
            break;
          case "reasoning-delta":
            reasoning.delta(part.text);
            break;
          case "tool-input-start":
            if (!part.providerExecuted) {
              reasoning.interrupted();
              events.start(part.id, part.toolName);
            }
            break;
          case "tool-input-delta":
            events.delta(part.id, part.delta);
            break;
          case "tool-call":
            if (part.providerExecuted) {
              break;
            }
            reasoning.interrupted();
            events.start(part.toolCallId, part.toolName);
            if (part.invalid) {
              // The SDK could not read the input, or it does not fit the
              // tool's schema. The SDK tells the model so; the tool never runs.
              events.abandon(part.toolCallId);
            } else {
              // Everything about the call's input has now been reported, so
              // the tool may run. See `toolSet`.
              gates.open(part.toolCallId);
            }
            break;
          case "finish-step":
            usage.add(part.usage.inputTokens, part.usage.outputTokens);
            // The tools of a step run before it finishes. A call that is
            // still waiting now was not run: the reply was cut off.
            events.abandonAll();
            break;
          case "finish":
            finishReason = part.finishReason;
            stoppedAtLimit = part.stoppedBy === "stop-condition";
            break;
          case "error":
            failure ??= part.error;
            failed = true;
            break;
          default:
            break;
        }
      }
      throwIfAborted(request.signal);
      if (failure !== undefined) {
        throw failure;
      }
      if (finishReason === undefined || finishReason === "interrupted") {
        throw incompleteReplyError(request.config.provider);
      }
      if (finishReason === "error") {
        throw harnessError(
          request.config.provider,
          "provider",
          "the provider reported an error without saying what it was"
        );
      }
    } catch (error) {
      // No tool starts after this, and one that is running is waited for, so
      // that what it did to the document is reported before the turn ends.
      gates.closeAll();
      await Promise.allSettled([...running]);
      events.abandonAll();
      if (completed.length > 0) {
        this.history.push(userMessage, ...withEveryCallAnswered(completed));
      }
      throw error;
    }

    gates.closeAll();
    if (finishReason === "content-filter") {
      // Declined. The turn stays out of the history, so that what was
      // declined is not sent again with every later message.
      return { stopReason: "refused" };
    }
    this.history.push(userMessage, ...withEveryCallAnswered(completed));
    if (finishReason === "length") {
      return { stopReason: "length" };
    }
    // The model was still asking for tools when the loop was stopped.
    return { stopReason: stoppedAtLimit ? "max-steps" : "done" };
  }
}

export function createConversation(): AgentConversation {
  return new AiSdkConversation();
}

/**
 * Ends the loop after a reply that was cut off at the output limit, declined,
 * or broken off by a failure. Left to itself the SDK calls the model again
 * whenever every tool call of a reply has an answer, and a call that stopped
 * in the middle has one: the SDK's own note that its input could not be read.
 */
const brokeOff: StopCondition<ToolSet> = ({ steps }) => {
  const reason = steps.at(-1)?.finishReason;
  return reason === "length" || reason === "content-filter" || reason === "error";
};

/**
 * Over the Responses API every OpenAI model is asked for summaries of its
 * reasoning, so that those that reason show it, and for each model that does
 * not the provider warns that it cannot. That warning is of this file's own
 * making and is dropped. The others go to the console, which is where the SDK
 * would have put them.
 */
const reportWarnings: WarningListener = ({ warnings, model }) => {
  for (const warning of warnings) {
    if (warning.type === "unsupported" && warning.feature === "reasoningSummary") {
      continue;
    }
    console.warn(`AI SDK warning${model ? ` (${model})` : ""}:`, warning);
  }
};

async function languageModel(config: AgentModelConfig): Promise<LanguageModel> {
  const apiKey = apiKeyOf(config);
  const baseURL = baseURLOf(config);
  switch (config.provider) {
    case "anthropic": {
      const { createAnthropic } = await import("@ai-sdk/anthropic");
      return createAnthropic({
        apiKey,
        // This provider adds only `/messages` to the address.
        baseURL: anthropicBaseURLOf(config, "with-version"),
        // Anthropic's API answers a browser only when this is sent.
        headers: { "anthropic-dangerous-direct-browser-access": "true" },
      })(config.model);
    }
    case "openai": {
      const { createOpenAI } = await import("@ai-sdk/openai");
      const provider = createOpenAI({ apiKey, baseURL });
      return openaiApiOf(config) === "responses"
        ? provider.responses(config.model)
        : provider.chat(config.model);
    }
    case "google": {
      const { createGoogle } = await import("@ai-sdk/google");
      return createGoogle({ apiKey, baseURL })(config.model);
    }
    default:
      throw new AgentHarnessError(
        "other",
        `The AI SDK harness has no provider called "${String(config.provider)}".`
      );
  }
}

function providerOptionsFor(
  config: AgentModelConfig,
  skipReasoningSummary: boolean
): ProviderOptions {
  const direct = baseURLOf(config) === undefined;
  switch (config.provider) {
    case "anthropic":
      return {
        anthropic: {
          // Has the API send a tool input as the model writes it.
          toolStreaming: true,
          ...(takesAdaptiveThinking(config.model)
            ? { thinking: { type: "adaptive", display: "summarized" } }
            : {}),
          // Only Anthropic's own API is known to take this.
          ...(direct && hasServerFallback(config.model)
            ? { fallbacks: "default" }
            : {}),
        },
      };
    case "openai":
      // Both settings belong to the Responses API. The provider package
      // would not send them over Chat Completions, only warn about them.
      return openaiApiOf(config) === "responses"
        ? {
            openai: {
              // Nothing is kept on OpenAI's servers: the history is sent
              // whole with every call.
              store: false,
              ...(skipReasoningSummary ? {} : { reasoningSummary: "auto" }),
            },
          }
        : {};
    case "google":
      return showsThoughts(config.model)
        ? { google: { thinkingConfig: { includeThoughts: true } } }
        : {};
    default:
      return {};
  }
}

/**
 * Whether a Gemini model can be asked for summaries of its thinking. The
 * provider package passes the setting on without checking, and the models
 * from before thinking reject it.
 */
function showsThoughts(model: string): boolean {
  return /^gemini-/.test(model) && !/^gemini-(?:1\.|2\.0)/.test(model);
}

/**
 * Lets a tool run only once the reader of the stream has reported everything
 * about its call. The SDK starts a tool as soon as the model call ends, which
 * can be before the last pieces of the call's input have been read from the
 * stream and passed on. A tool that ran then would act before the panel had
 * the whole of what it was asked to do.
 */
class ToolGates {
  private readonly opened = new Set<string>();
  private readonly waiting = new Map<string, (open: boolean) => void>();
  private closed = false;

  /** Resolves true once `open` was called for the id, false if the turn ends first. */
  passed(id: string): Promise<boolean> {
    if (this.opened.has(id)) {
      return Promise.resolve(true);
    }
    if (this.closed) {
      return Promise.resolve(false);
    }
    return new Promise((resolve) => {
      this.waiting.set(id, resolve);
    });
  }

  open(id: string): void {
    this.opened.add(id);
    this.waiting.get(id)?.(true);
    this.waiting.delete(id);
  }

  closeAll(): void {
    this.closed = true;
    for (const resolve of this.waiting.values()) {
      resolve(false);
    }
    this.waiting.clear();
  }
}

/** The harness-neutral tools as AI SDK tools, built from their JSON Schemas. */
function toolSet(
  request: AgentTurnRequest,
  events: ToolCallEvents,
  gates: ToolGates,
  running: Set<Promise<unknown>>
): ToolSet {
  const tools: ToolSet = {};
  for (const tool of request.tools) {
    const run = async (input: unknown, id: string): Promise<AgentToolResult> => {
      if (!(await gates.passed(id)) || request.signal.aborted) {
        return notRunResult(tool.name, STOPPED_FIRST);
      }
      return runParsedToolCall(request, events, id, tool.name, input);
    };
    tools[tool.name] = dynamicTool({
      description: tool.description,
      inputSchema: jsonSchema(tool.inputSchema as JSONSchema7, {
        // The SDK parses the input strictly and then asks here whether it
        // fits. An input that does not is never run: the SDK answers the
        // model with what was wrong.
        validate: (value) => {
          const problem = isRecord(value)
            ? schemaProblem(tool.inputSchema, value)
            : "the input is not a JSON object";
          return problem
            ? { success: false, error: new Error(problem) }
            : { success: true, value };
        },
      }),
      execute: (input, options) => {
        const result = run(input, options.toolCallId);
        running.add(result);
        void result.finally(() => running.delete(result));
        return result;
      },
      toModelOutput: ({ output }) => {
        const result = output as AgentToolResult;
        return {
          type: result.isError ? "error-text" : "text",
          value: toolResultText(result) || "(no output)",
        };
      },
    });
  }
  return tools;
}

/**
 * The messages of the completed steps, with an error result added for any
 * tool call that has none. A reply cut off at the output limit can end in a
 * call that was never run, and no provider takes back a call without a result.
 */
function withEveryCallAnswered(messages: readonly ModelMessage[]): ModelMessage[] {
  const answered = new Set<string>();
  for (const message of messages) {
    if (message.role === "tool") {
      for (const part of message.content) {
        if (part.type === "tool-result") {
          answered.add(part.toolCallId);
        }
      }
    }
  }
  const out: ModelMessage[] = [];
  for (const message of messages) {
    out.push(message);
    if (message.role !== "assistant" || typeof message.content === "string") {
      continue;
    }
    const unanswered = message.content.filter(
      (part) =>
        part.type === "tool-call" &&
        part.providerExecuted !== true &&
        !answered.has(part.toolCallId)
    );
    if (unanswered.length > 0) {
      out.push({
        role: "tool",
        content: unanswered.flatMap((part) =>
          part.type === "tool-call"
            ? [
                {
                  type: "tool-result" as const,
                  toolCallId: part.toolCallId,
                  toolName: part.toolName,
                  output: {
                    type: "error-text" as const,
                    value: toolResultText(notRunResult(part.toolName, CUT_OFF)),
                  },
                },
              ]
            : []
        ),
      });
    }
  }
  return out;
}

// --- Failures ---

function toHarnessError(provider: AgentProviderId, error: unknown): AgentHarnessError {
  if (error instanceof AgentHarnessError) {
    return error;
  }
  let thrown = error instanceof BrokenStreamError ? error.cause : error;
  // After its retries the SDK reports them all. The last says why it gave up.
  if (RetryError.isInstance(thrown)) {
    thrown = thrown.lastError;
  }
  if (UnsupportedFunctionalityError.isInstance(thrown)) {
    return unsupportedError(provider, thrown);
  }
  if (APICallError.isInstance(thrown)) {
    const status = thrown.statusCode;
    if (status === undefined) {
      return harnessError(provider, "network", causeText(thrown), { cause: thrown });
    }
    if (status < 400) {
      // The provider answered, and then the answer could not be read to its end.
      return harnessError(
        provider,
        "network",
        `the connection was lost while the reply was arriving (${causeText(thrown)})`,
        { cause: thrown }
      );
    }
    return harnessError(
      provider,
      isInvalidGoogleKey(provider, thrown) ? "auth" : kindForStatus(status),
      thrown.message,
      { status, cause: thrown }
    );
  }
  if (StreamProviderError.isInstance(thrown)) {
    return harnessError(
      provider,
      thrown.statusCode === undefined
        ? kindForErrorType(String(thrown.type ?? thrown.code ?? ""))
        : kindForStatus(thrown.statusCode),
      thrown.message,
      { status: thrown.statusCode, cause: thrown }
    );
  }
  if (error instanceof BrokenStreamError) {
    // Not something the provider said: the connection died under the reply.
    return harnessError(
      provider,
      "network",
      `the connection was lost while the reply was arriving (${errorText(thrown)})`,
      { cause: thrown }
    );
  }
  if (isRecord(thrown) && typeof thrown.message === "string") {
    // An error event of the provider's that the SDK passed on as it came.
    return harnessError(
      provider,
      kindForErrorType(String(thrown.type ?? thrown.code ?? thrown.status ?? "")),
      thrown.message,
      { cause: thrown }
    );
  }
  return harnessError(provider, "other", errorText(thrown), { cause: thrown });
}

/**
 * The provider package declined by itself, before anything was sent.
 *
 * The case that matters: OpenAI's models from GPT-5.4 on take function tools
 * over Chat Completions only with their reasoning switched off, and the ones
 * that cannot switch it off (GPT-6.2 Astra and Sol among them) not at all.
 * The package knows which is which. For the first kind it switches the
 * reasoning off, for the second it declines. Over the Responses API they all
 * take tools.
 */
function unsupportedError(
  provider: AgentProviderId,
  thrown: UnsupportedFunctionalityError
): AgentHarnessError {
  const hint =
    provider === "openai" && /Chat Completions/i.test(thrown.functionality)
      ? " Choose the Responses API for OpenAI in the settings. Left on automatic, a custom API address is spoken to over Chat Completions."
      : "";
  const error = new AgentHarnessError(
    "bad-request",
    `The AI SDK cannot do this: ${thrown.functionality}.${hint}`
  );
  error.cause = thrown;
  return error;
}

/** A provider's error that arrived inside a stream has a type and no status. */
function kindForErrorType(type: string): AgentErrorKind {
  if (/auth|permission|api_key/i.test(type)) {
    return "auth";
  }
  if (/rate_limit|quota|exhausted/i.test(type)) {
    return "rate-limit";
  }
  if (/invalid_request|not_found|too_large|billing/i.test(type)) {
    return "bad-request";
  }
  if (/timeout/i.test(type)) {
    return "network";
  }
  return "provider";
}

/** Google answers a wrong API key with a 400, as if the request were malformed. */
function isInvalidGoogleKey(provider: AgentProviderId, error: APICallError): boolean {
  return (
    provider === "google" &&
    error.statusCode === 400 &&
    /API_KEY_INVALID|API key not valid/i.test(
      `${error.message} ${error.responseBody ?? ""}`
    )
  );
}

/**
 * OpenAI rejects a request for reasoning summaries from an organization it
 * has not verified. The turn can be made without them.
 */
function isReasoningSummaryRefusal(error: unknown): boolean {
  let thrown = error instanceof BrokenStreamError ? error.cause : error;
  if (RetryError.isInstance(thrown)) {
    thrown = thrown.lastError;
  }
  return (
    APICallError.isInstance(thrown) &&
    refusesReasoningSummary(
      thrown.statusCode,
      `${thrown.message} ${thrown.responseBody ?? ""}`
    )
  );
}
