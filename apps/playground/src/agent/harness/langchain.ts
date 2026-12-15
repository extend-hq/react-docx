import { createAgent, createMiddleware, modelCallLimitMiddleware } from "langchain";
import { ChatOpenAICompletions, ChatOpenAIResponses } from "@langchain/openai";
import type OpenAI from "openai";
import {
  AIMessage,
  AIMessageChunk,
  ToolMessage,
  HumanMessage,
  isAIMessage,
  type BaseMessage,
} from "@langchain/core/messages";
import { tool, type ToolRunnableConfig } from "@langchain/core/tools";
import type { AgentConversation } from "../types";
import { frameworkConversation } from "./framework-turn";
import {
  apiKeyOf,
  baseURLOf,
  incompleteReplyError,
  harnessError,
  isRecord,
  maxStepsOf,
  openaiApiOf,
  openaiReasoningEffort,
  parseToolInput,
  throwIfAborted,
  toolResultText,
  userText,
} from "./shared";

class CompletionsModel extends ChatOpenAICompletions {
  protected override _convertCompletionsDeltaToBaseMessageChunk(
    delta: Record<string, unknown>,
    response: OpenAI.Chat.Completions.ChatCompletionChunk,
    role?: OpenAI.Chat.ChatCompletionRole
  ) {
    const chunk = super._convertCompletionsDeltaToBaseMessageChunk(delta, response, role);
    if (typeof delta.refusal === "string") chunk.additional_kwargs.refusal = delta.refusal;
    return chunk;
  }
}

type ModelRequestOptions = Parameters<ChatOpenAIResponses["completionWithRetry"]>[1];

class ResponsesModel extends ChatOpenAIResponses {
  override completionWithRetry(
    request: OpenAI.Responses.ResponseCreateParamsStreaming,
    options?: ModelRequestOptions
  ): Promise<AsyncIterable<OpenAI.Responses.ResponseStreamEvent>>;
  override completionWithRetry(
    request: OpenAI.Responses.ResponseCreateParamsNonStreaming,
    options?: ModelRequestOptions
  ): Promise<OpenAI.Responses.Response>;
  override async completionWithRetry(
    request:
      | OpenAI.Responses.ResponseCreateParamsStreaming
      | OpenAI.Responses.ResponseCreateParamsNonStreaming,
    options?: ModelRequestOptions
  ): Promise<OpenAI.Responses.Response | AsyncIterable<OpenAI.Responses.ResponseStreamEvent>> {
    if (!request.stream) return super.completionWithRetry(request, options);
    const stream = await super.completionWithRetry(request, options);
    return (async function* () {
      for await (const event of stream) {
        if (event.type === "response.failed")
          throw harnessError(
            "openai",
            "provider",
            event.response.error?.message ?? "The response failed."
          );
        yield event;
      }
    })();
  }
}

export function createConversation(): AgentConversation {
  let history: BaseMessage[] = [];
  return frameworkConversation(
    async (turn) => {
      const { request, events } = turn;
      const responses = openaiApiOf(request.config) === "responses";
      const effort = openaiReasoningEffort(request);
      const slots = new Map<string, string>();
      const previous = history;
      let stopped: "refused" | "length" | undefined;
      let incomplete = false;
      const stop = new Error("Model stopped before completing the turn");
      const Model = responses ? ResponsesModel : CompletionsModel;
      const model = new Model({
        model: request.config.model,
        apiKey: apiKeyOf(request.config),
        configuration: { baseURL: baseURLOf(request.config), dangerouslyAllowBrowser: true },
        streaming: true,
        maxRetries: 0,
        ...(effort && { reasoning: { effort } }),
        ...(responses
          ? {
              zdrEnabled: true,
              supportsStrictToolCalling: false,
              modelKwargs: { store: false, include: ["reasoning.encrypted_content"] },
            }
          : {}),
        callbacks: [
          {
            handleLLMNewToken(token, _indices, runId, _parent, _tags, fields) {
              if (request.signal.aborted) return;
              if (token) request.onEvent({ type: "text", delta: token });
              const message =
                fields?.chunk && "message" in fields.chunk ? fields.chunk.message : undefined;
              if (!(message instanceof AIMessageChunk)) return;
              for (const chunk of message.tool_call_chunks ?? []) {
                const slot = runId + "/" + (chunk.index ?? 0);
                if (chunk.id && chunk.name) {
                  slots.set(slot, chunk.id);
                  events.start(chunk.id, chunk.name);
                }
                const id = slots.get(slot);
                if (id && chunk.args) events.delta(id, chunk.args);
              }
              if (message.usage_metadata)
                turn.usage.add(
                  message.usage_metadata.input_tokens,
                  message.usage_metadata.output_tokens
                );
            },
          },
        ],
      });
      const tools = request.tools.map((def) =>
        tool(
          async (input: unknown, config: ToolRunnableConfig) => {
            const result = await turn.execute(def, input, config.toolCall?.id);
            return (result.isError ? "Error: " : "") + toolResultText(result);
          },
          {
            name: def.name,
            description: def.description,
            schema: def.inputSchema as Parameters<typeof tool>[1]["schema"],
          }
        )
      );
      const agent = createAgent({
        model,
        tools,
        systemPrompt: request.system,
        middleware: [
          createMiddleware({
            name: "ValidateResponse",
            async wrapModelCall(modelRequest, next) {
              const message = await next(modelRequest);
              const meta = message.response_metadata;
              const finish = meta.normalized_finish_reason;
              const refusal = message.additional_kwargs.refusal;
              if (
                refusal ||
                finish === "refusal" ||
                finish === "content_filter" ||
                (isRecord(meta.incomplete_details) &&
                  meta.incomplete_details.reason === "content_filter")
              ) {
                if (typeof refusal === "string") request.onEvent({ type: "text", delta: refusal });
                stopped = "refused";
                throw stop;
              }
              if (finish === "length" || meta.status === "incomplete") {
                stopped = "length";
                throw stop;
              }
              if (!meta.finish_reason) {
                incomplete = true;
                throw stop;
              }
              // Keep invalid calls paired with a tool result. Execution validates the original streamed arguments.
              if (message.invalid_tool_calls?.length) {
                const invalid = message.invalid_tool_calls.flatMap((call) =>
                  call.name && call.id ? [{ name: call.name, id: call.id, args: {} }] : []
                );
                return new AIMessage({
                  ...message,
                  tool_calls: [...(message.tool_calls ?? []), ...invalid],
                  invalid_tool_calls: [],
                });
              }
              return message;
            },
            async wrapToolCall(toolRequest, next) {
              const { id, name, args } = toolRequest.toolCall;
              const definition = request.tools.find((t) => t.name === name);
              if (id && definition) {
                const raw = events.textOf(id) || JSON.stringify(args);
                const parsed = parseToolInput(definition, raw);
                if (!parsed.ok) {
                  const result = await turn.execute(definition, args, id);
                  return new ToolMessage({
                    tool_call_id: id,
                    name,
                    content: "Error: " + toolResultText(result),
                    status: "error",
                  });
                }
              }
              return next(toolRequest);
            },
          }),
          modelCallLimitMiddleware({ runLimit: maxStepsOf(request), exitBehavior: "error" }),
        ],
      });
      try {
        const stream = await agent.stream(
          { messages: [...history, new HumanMessage(userText(request))] },
          {
            streamMode: "values",
            signal: request.signal,
            recursionLimit: maxStepsOf(request) * 6 + 10,
          }
        );
        for await (const state of stream) {
          const last = state.messages.at(-1);
          if (!last) continue;
          if (isAIMessage(last) && last.tool_calls?.length) continue;
          if (last.type === "tool" || isAIMessage(last)) history = state.messages;
        }
      } catch (error) {
        if (incomplete) throw incompleteReplyError("openai");
        if (stopped) {
          if (stopped === "refused") history = previous;
          return { stopReason: stopped };
        }
        if (isRecord(error) && error.name === "ModelCallLimitMiddlewareError")
          return { stopReason: "max-steps" };
        throw error;
      }
      throwIfAborted(request.signal);
      return { stopReason: "done" };
    },
    () => {
      history = [];
    }
  );
}
