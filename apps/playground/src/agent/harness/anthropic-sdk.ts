/**
 * The Anthropic SDK harness: the tool loop written out by hand over the
 * Messages API, one streamed model call at a time. The loop has to live here,
 * in the page, because the tools act on the editor that is open in it.
 *
 * It reads the raw stream events and puts the reply together itself, instead
 * of using the SDK's `messages.stream()` helper. The helper gives up on the
 * whole reply when a tool input the model wrote is not valid JSON; here that
 * call is answered with an error the model can read, and the turn goes on.
 *
 * The history is the SDK's own message list. A reply's content goes back to
 * the model exactly as it came, thinking blocks included.
 */

import Anthropic from "@anthropic-ai/sdk";
import type { AgentToolResult } from "@extend-ai/react-docx/agent";

import { AgentHarnessError } from "../types";
import type {
  AgentConversation,
  AgentErrorKind,
  AgentStopReason,
  AgentTurnRequest,
  AgentTurnResult,
} from "../types";
import {
  BrokenStreamError,
  CUT_OFF,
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
  readStream,
  runToolCall,
  takesAdaptiveThinking,
  throwIfAborted,
  toolResultText,
  userText,
} from "./shared";

type MessageParam = Anthropic.Beta.BetaMessageParam;
type Message = Anthropic.Beta.BetaMessage;
type ContentBlock = Anthropic.Beta.BetaContentBlock;
type ToolUseBlock = Anthropic.Beta.BetaToolUseBlock;
type ToolResultBlockParam = Anthropic.Beta.BetaToolResultBlockParam;
type CreateParams = Anthropic.Beta.MessageCreateParamsStreaming;

/**
 * Well under every current model's output limit, and large enough that a
 * reply carrying a long edit is not cut off. Safe to ask for because the
 * reply is streamed.
 */
const MAX_OUTPUT_TOKENS = 64000;

/** Lets Anthropic retry a safety refusal on another model within one request. */
const SERVER_FALLBACK_BETA = "server-side-fallback-2026-07-01";

class AnthropicConversation implements AgentConversation {
  private history: MessageParam[] = [];
  private running = false;

  reset(): void {
    this.history = [];
  }

  async send(request: AgentTurnRequest): Promise<AgentTurnResult> {
    if (this.running) {
      throw busyError();
    }
    this.running = true;

    const history = this.history;
    // Where the history goes back to if a model call fails: the start of the
    // turn until one of its steps is complete, then the end of that step.
    let settled = history.length;
    const events = new ToolCallEvents(request);

    try {
      throwIfAborted(request.signal);
      const client = new Anthropic({
        apiKey: apiKeyOf(request.config),
        // This SDK adds `/v1/messages` to the address itself.
        baseURL: anthropicBaseURLOf(request.config, "root"),
        dangerouslyAllowBrowser: true,
      });
      const usage = new TurnUsage(request);
      const turnStart = history.length;
      history.push({ role: "user", content: userText(request) });

      const maxSteps = maxStepsOf(request);
      for (let step = 0; step < maxSteps; step += 1) {
        const message = await streamReply(client, request, history, events);
        usage.add(
          (message.usage?.input_tokens ?? 0) +
            (message.usage?.cache_creation_input_tokens ?? 0) +
            (message.usage?.cache_read_input_tokens ?? 0),
          message.usage?.output_tokens
        );

        if (message.stop_reason === "refusal") {
          // A refused reply is to be thrown away, whatever arrived of it, and
          // the turn that drew it must not be sent again, or the next request
          // is refused for the same reason. So the whole turn leaves the
          // history.
          events.abandonAll();
          history.length = turnStart;
          settled = turnStart;
          return { stopReason: "refused" };
        }

        const stopReason = stopReasonOf(message.stop_reason);
        const content = contentToKeep(message.content, stopReason === "length");
        const toolUses = content.filter(
          (block): block is ToolUseBlock => block.type === "tool_use"
        );
        // A call that is not among `toolUses` sat before a fallback to
        // another model. It is not sent back and never runs.
        events.abandonAll(new Set(toolUses.map((block) => block.id)));
        if (content.length > 0) {
          history.push({ role: "assistant", content });
        }

        if (message.stop_reason === "tool_use" && toolUses.length > 0) {
          const results: ToolResultBlockParam[] = [];
          for (const block of toolUses) {
            let result: AgentToolResult;
            if (request.signal.aborted) {
              events.abandon(block.id);
              result = notRunResult(block.name, STOPPED_FIRST);
            } else {
              result = await runToolCall(request, events, block.id);
            }
            results.push(toolResultBlock(block.id, result));
          }
          // Every result of one reply goes back in one user message.
          history.push({ role: "user", content: results });
          settled = history.length;
          throwIfAborted(request.signal);
          continue;
        }

        if (
          message.stop_reason === "pause_turn" ||
          message.stop_reason === "compaction"
        ) {
          // The API stopped part-way through a turn of its own and wants the
          // conversation sent back as it stands, to carry on from there.
          settled = history.length;
          continue;
        }

        // The reply ends the turn. A tool call in it was not asked for in the
        // normal way: the reply was cut off part-way. So it is answered with
        // an error instead of being run, which also leaves a history the API
        // accepts.
        events.abandonAll();
        if (toolUses.length > 0) {
          history.push({
            role: "user",
            content: toolUses.map((block) =>
              toolResultBlock(block.id, notRunResult(block.name, CUT_OFF))
            ),
          });
        }
        return { stopReason };
      }
      return { stopReason: "max-steps" };
    } catch (error) {
      events.abandonAll();
      history.length = settled;
      throw request.signal.aborted
        ? abortError(request.signal)
        : toHarnessError(error);
    } finally {
      this.running = false;
    }
  }
}

export function createConversation(): AgentConversation {
  return new AnthropicConversation();
}

/**
 * One model call: sends the history, reports the reply as it streams, and
 * resolves with the whole of it once the API has said how it ended.
 */
async function streamReply(
  client: Anthropic,
  request: AgentTurnRequest,
  history: readonly MessageParam[],
  events: ToolCallEvents
): Promise<Message> {
  throwIfAborted(request.signal);
  const { config } = request;
  const params: CreateParams = {
    model: config.model,
    max_tokens: MAX_OUTPUT_TOKENS,
    messages: [...history],
    stream: true,
  };
  if (request.system) {
    params.system = request.system;
  }
  if (request.tools.length > 0) {
    params.tools = request.tools.map((tool) => ({
      name: tool.name,
      description: tool.description,
      input_schema: { ...tool.inputSchema, type: "object" as const },
      // Has the API send a tool input as the model writes it, instead of
      // holding each parameter back until it is whole. The API then no longer
      // checks the input, which is why `runToolCall` parses it strictly and
      // checks it against the schema before the tool runs.
      eager_input_streaming: true,
    }));
  }
  if (takesAdaptiveThinking(config.model)) {
    params.thinking = { type: "adaptive", display: "summarized" };
    params.output_config = { effort: "low" };
  }
  // Only Anthropic's own API is known to take this. A proxy or gateway at a
  // custom address may reject it, and a turn can do without.
  if (baseURLOf(config) === undefined && hasServerFallback(config.model)) {
    params.betas = [SERVER_FALLBACK_BETA];
    params.fallbacks = "default";
  }

  const stream = await client.beta.messages.create(params, {
    signal: request.signal,
  });

  let message: Message | undefined;
  let finished = false;
  // The client tool calls of this reply, by the index of their content block.
  const toolIds = new Map<number, string>();
  // The input text of tool blocks the API runs itself. It is not this
  // harness's to report, but the block still has to be put together.
  const serverInputs = new Map<number, string>();

  for await (const event of readStream(stream)) {
    // Events already received keep coming after an abort. They are not wanted.
    if (request.signal.aborted) {
      break;
    }
    if (event.type === "message_start") {
      message = { ...event.message, content: [...event.message.content] };
      continue;
    }
    if (!message) {
      continue;
    }
    switch (event.type) {
      case "content_block_start": {
        const block = event.content_block;
        message.content[event.index] = block;
        if (block.type === "tool_use") {
          toolIds.set(event.index, block.id);
          events.start(block.id, block.name);
        }
        break;
      }
      case "content_block_delta": {
        const block = message.content[event.index];
        const { delta } = event;
        if (!block) {
          break;
        }
        switch (delta.type) {
          case "text_delta":
            if (block.type === "text") {
              message.content[event.index] = {
                ...block,
                text: block.text + delta.text,
              };
              if (delta.text) {
                request.onEvent({ type: "text", delta: delta.text });
              }
            }
            break;
          case "citations_delta":
            if (block.type === "text") {
              message.content[event.index] = {
                ...block,
                citations: [...(block.citations ?? []), delta.citation],
              };
            }
            break;
          case "thinking_delta":
            if (block.type === "thinking") {
              message.content[event.index] = {
                ...block,
                thinking: block.thinking + delta.thinking,
              };
              if (delta.thinking) {
                request.onEvent({ type: "reasoning", delta: delta.thinking });
              }
            }
            break;
          case "signature_delta":
            if (block.type === "thinking") {
              message.content[event.index] = {
                ...block,
                signature: delta.signature,
              };
            }
            break;
          case "input_json_delta": {
            const id = toolIds.get(event.index);
            if (id !== undefined) {
              events.delta(id, delta.partial_json);
            } else {
              serverInputs.set(
                event.index,
                (serverInputs.get(event.index) ?? "") + delta.partial_json
              );
            }
            break;
          }
          case "compaction_delta":
            if (block.type === "compaction") {
              message.content[event.index] = {
                ...block,
                content: delta.content,
                ...("encrypted_content" in delta
                  ? { encrypted_content: delta.encrypted_content }
                  : {}),
              };
            }
            break;
          default:
            break;
        }
        break;
      }
      case "content_block_stop": {
        const block = message.content[event.index];
        if (block?.type === "tool_use") {
          // A server that sends an input whole, in the event that opens the
          // block, has streamed no text. Its input is reported as one piece.
          if (
            events.textOf(block.id).trim() === "" &&
            isRecord(block.input) &&
            Object.keys(block.input).length > 0
          ) {
            events.delta(block.id, JSON.stringify(block.input));
          }
          // What goes into the history has to be an object, which the text
          // the model wrote may not be. The text itself is read, strictly,
          // when the call is run.
          message.content[event.index] = {
            ...block,
            input: objectFrom(events.textOf(block.id)),
          };
        } else if (
          block?.type === "server_tool_use" ||
          block?.type === "mcp_tool_use"
        ) {
          const text = serverInputs.get(event.index);
          if (text) {
            message.content[event.index] = { ...block, input: objectFrom(text) };
          }
        }
        break;
      }
      case "message_delta": {
        message.stop_reason = event.delta.stop_reason;
        message.stop_sequence = event.delta.stop_sequence;
        message.stop_details = event.delta.stop_details ?? null;
        if (event.delta.container != null) {
          message.container = event.delta.container;
        }
        if (event.context_management != null) {
          message.context_management = event.context_management;
        }
        // The counts are totals for the whole reply, left out where they do
        // not apply: so each one that is given replaces what was there.
        const counts = event.usage;
        message.usage = {
          ...message.usage,
          ...(counts?.output_tokens != null
            ? { output_tokens: counts.output_tokens }
            : {}),
          ...(counts?.input_tokens != null
            ? { input_tokens: counts.input_tokens }
            : {}),
          ...(counts?.cache_creation_input_tokens != null
            ? { cache_creation_input_tokens: counts.cache_creation_input_tokens }
            : {}),
          ...(counts?.cache_read_input_tokens != null
            ? { cache_read_input_tokens: counts.cache_read_input_tokens }
            : {}),
        };
        break;
      }
      case "message_stop":
        finished = true;
        break;
      default:
        break;
    }
  }

  // The SDK ends the stream quietly when its request is aborted.
  throwIfAborted(request.signal);
  if (!message || !finished || message.stop_reason == null) {
    throw incompleteReplyError("anthropic");
  }
  return message;
}

/** The object a JSON text holds, or an empty one when it holds none. */
function objectFrom(text: string): Record<string, unknown> {
  try {
    const value: unknown = JSON.parse(text);
    return isRecord(value) ? value : {};
  } catch {
    return {};
  }
}

/**
 * What of a reply goes into the history: all of it, unchanged, with two
 * exceptions that the API's own rules make.
 *
 * When the reply was cut off while the model was still thinking, the last
 * block is a thinking block that never got its signature, and the API does
 * not take such a block back.
 *
 * When Anthropic moved the reply to another model part-way (a `fallback`
 * block marks where), the first model's thinking and tool calls from before
 * that point must not be sent back.
 */
function contentToKeep(content: ContentBlock[], cutOff: boolean): ContentBlock[] {
  let kept = content.filter((block) => block !== undefined);
  const last = kept.at(-1);
  if (cutOff && last?.type === "thinking" && !last.signature) {
    kept = kept.slice(0, -1);
  }

  let lastFallback = -1;
  kept.forEach((block, index) => {
    if (block.type === "fallback") {
      lastFallback = index;
    }
  });
  if (lastFallback < 0) {
    return kept;
  }
  return kept.filter((block, index) => {
    if (index >= lastFallback) {
      return true;
    }
    const type: string = block.type;
    return (
      type !== "thinking" &&
      type !== "redacted_thinking" &&
      type !== "connector_text" &&
      type !== "tool_use"
    );
  });
}

function toolResultBlock(
  toolUseId: string,
  result: AgentToolResult
): ToolResultBlockParam {
  return {
    type: "tool_result",
    tool_use_id: toolUseId,
    content: toolResultText(result) || "(no output)",
    ...(result.isError ? { is_error: true } : {}),
  };
}

function stopReasonOf(reason: Message["stop_reason"]): AgentStopReason {
  switch (reason) {
    case "max_tokens":
    case "model_context_window_exceeded":
      return "length";
    case "refusal":
      return "refused";
    default:
      return "done";
  }
}

function toHarnessError(error: unknown): AgentHarnessError {
  if (error instanceof AgentHarnessError) {
    return error;
  }
  // A failure the stream itself reported is told by what the stream threw.
  const midReply = error instanceof BrokenStreamError;
  const thrown = midReply ? error.cause : error;
  if (thrown instanceof Anthropic.APIConnectionError) {
    const detail =
      thrown instanceof Anthropic.APIConnectionTimeoutError
        ? "the request timed out"
        : causeText(thrown);
    return harnessError(
      "anthropic",
      "network",
      midReply
        ? `the connection was lost while the reply was arriving (${detail})`
        : detail,
      { cause: thrown }
    );
  }
  if (thrown instanceof Anthropic.APIError) {
    const status = typeof thrown.status === "number" ? thrown.status : undefined;
    return harnessError(
      "anthropic",
      status === undefined ? kindForErrorType(thrown.type) : kindForStatus(status),
      thrown.apiMessage ?? thrown.message,
      { status, cause: thrown }
    );
  }
  if (midReply) {
    // Not something the API said: the connection died under the reply.
    return harnessError(
      "anthropic",
      "network",
      `the connection was lost while the reply was arriving (${errorText(thrown)})`,
      { cause: thrown }
    );
  }
  return harnessError("anthropic", "other", errorText(error), { cause: error });
}

/** An error that arrives inside a stream has no HTTP status, only a type. */
function kindForErrorType(type: string | null): AgentErrorKind {
  switch (type) {
    case "authentication_error":
    case "permission_error":
      return "auth";
    case "rate_limit_error":
      return "rate-limit";
    case "invalid_request_error":
    case "not_found_error":
    case "request_too_large":
    case "billing_error":
      return "bad-request";
    case "timeout_error":
      return "network";
    case "overloaded_error":
    case "api_error":
      return "provider";
    default:
      return "other";
  }
}
