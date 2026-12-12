import {
  BaseTool,
  Gemini,
  InMemorySessionService,
  LlmAgent,
  Runner,
  StreamingMode,
  type LlmResponse,
  type LlmRequest,
  type Event,
  type RunAsyncToolRequest,
} from "@google/adk";
import type { AgentTool } from "@extend-ai/react-docx/agent";
import type { AgentConversation, AgentStopReason } from "../types";
import { FrameworkTurn, frameworkConversation } from "./framework-turn";
import {
  apiKeyOf,
  baseURLOf,
  googleThinkingConfig,
  harnessError,
  incompleteReplyError,
  kindForStatus,
  maxStepsOf,
  throwIfAborted,
  toolResultText,
  userText,
} from "./shared";

const refusalReasons = [
  "SAFETY",
  "PROHIBITED_CONTENT",
  "BLOCKLIST",
  "SPII",
  "RECITATION",
  "IMAGE_SAFETY",
];

class DocumentTool extends BaseTool {
  constructor(private readonly definition: AgentTool, private readonly turn: FrameworkTurn) {
    super({ name: definition.name, description: definition.description });
  }
  override _getDeclaration() {
    return {
      name: this.name,
      description: this.description,
      parametersJsonSchema: this.definition.inputSchema,
    };
  }
  override async runAsync({ args, toolContext }: RunAsyncToolRequest) {
    const result = await this.turn.execute(this.definition, args, toolContext.functionCallId);
    return result.isError ? { error: toolResultText(result) } : { content: toolResultText(result) };
  }
}

class PlaygroundGemini extends Gemini {
  private calls = 0;
  stopReason: AgentStopReason = "done";
  error?: unknown;

  constructor(private readonly turn: FrameworkTurn) {
    const { config } = turn.request;
    super({
      model: config.model,
      apiKey: apiKeyOf(config),
      vertexai: false,
      useInteractionsApi: false,
    });
  }
  protected override getHttpOptions() {
    const options = super.getHttpOptions();
    const url = baseURLOf(this.turn.request.config);
    if (!url) return options;
    const version = url.match(/\/(v\d+[a-z]*\d*)$/);
    return {
      ...options,
      baseUrl: version ? url.slice(0, -version[0].length) : url,
      apiVersion: version?.[1] ?? "v1beta",
    };
  }
  override async *generateContentAsync(
    request: LlmRequest,
    stream?: boolean,
    signal?: AbortSignal
  ): AsyncGenerator<LlmResponse> {
    if (++this.calls > maxStepsOf(this.turn.request)) {
      this.stopReason = "max-steps";
      return;
    }
    let final: LlmResponse = {};
    const parts: NonNullable<NonNullable<LlmResponse["content"]>["parts"]> = [];
    try {
      for await (const response of super.generateContentAsync(request, stream, signal)) {
        if (response.errorCode && refusalReasons.includes(response.errorCode))
          this.stopReason = "refused";
        if (
          (response.errorCode || response.errorMessage) &&
          !response.finishReason &&
          this.stopReason !== "refused"
        ) {
          yield response;
          return;
        }
        if (response.finishReason) final.finishReason = response.finishReason;
        if (response.usageMetadata) final.usageMetadata = response.usageMetadata;
        if (response.partial) {
          // Only completed calls may reach the runner's tool dispatcher.
          const text = response.content?.parts?.filter((part) => part.text);
          if (text?.length) yield { ...response, content: { role: "model", parts: text } };
        } else {
          parts.push(...(response.content?.parts ?? []));
          final = {
            ...final,
            ...response,
            finishReason: response.finishReason ?? final.finishReason,
          };
        }
      }
      throwIfAborted(this.turn.request.signal);
      if (!final.finishReason && this.stopReason !== "refused")
        throw incompleteReplyError("google");
      if (final.finishReason === "MAX_TOKENS") this.stopReason = "length";
      else if (final.finishReason && refusalReasons.includes(final.finishReason))
        this.stopReason = "refused";
      if (this.stopReason === "done" && final.finishReason !== "STOP") {
        throw harnessError("google", "provider", final.errorMessage || final.finishReason);
      }
      const completed =
        this.stopReason === "done" ? parts : parts.filter((part) => !part.functionCall);
      yield {
        ...final,
        errorCode: undefined,
        errorMessage: undefined,
        partial: false,
        content: { role: "model", parts: completed },
      };
    } catch (error) {
      this.error = error;
      throw error;
    }
  }
}

export function createConversation(): AgentConversation {
  let history: Event[] = [];
  return frameworkConversation(
    async (turn) => {
      const { request } = turn;
      const identity = { appName: "docx_playground", userId: "editor" };
      const sessions = new InMemorySessionService();
      const session = await sessions.createSession(identity);
      for (const event of history) await sessions.appendEvent({ session, event });
      const model = new PlaygroundGemini(turn);
      const thinkingConfig = googleThinkingConfig(request.config.model, "LOW") as
        NonNullable<LlmRequest["config"]>["thinkingConfig"];
      const agent = new LlmAgent({
        name: "document_assistant",
        instruction: async () => request.system,
        model,
        generateContentConfig: thinkingConfig ? { thinkingConfig } : undefined,
        tools: request.tools.map((def) => new DocumentTool(def, turn)),
      });
      const runner = new Runner({ appName: identity.appName, agent, sessionService: sessions });
      let complete = false;
      let streamedText = false;
      let streamedThought = false;
      try {
        for await (const event of runner.runAsync({
          userId: identity.userId,
          sessionId: session.id,
          abortSignal: request.signal,
          newMessage: { role: "user", parts: [{ text: userText(request) }] },
          runConfig: { streamingMode: StreamingMode.SSE, maxLlmCalls: maxStepsOf(request) + 1 },
        })) {
          throwIfAborted(request.signal);
          if (model.error) throw model.error;
          if (event.errorMessage || event.errorCode) {
            const status = Number(event.errorCode) || undefined;
            throw harnessError(
              "google",
              status ? kindForStatus(status) : "provider",
              event.errorMessage ?? String(event.errorCode),
              { status }
            );
          }
          for (const part of event.content?.parts ?? []) {
            if (!part.text || event.content?.role !== "model") continue;
            if (event.partial || !(part.thought ? streamedThought : streamedText)) {
              request.onEvent({ type: part.thought ? "reasoning" : "text", delta: part.text });
            }
            if (event.partial && part.thought) streamedThought = true;
            if (event.partial && !part.thought) streamedText = true;
          }
          if (!event.partial) {
            streamedText = streamedThought = false;
            if (event.usageMetadata)
              turn.usage.add(
                event.usageMetadata.promptTokenCount,
                event.usageMetadata.candidatesTokenCount
              );
          }
        }
        throwIfAborted(request.signal);
        if (model.error) throw model.error;
        complete = model.stopReason === "done";
        return { stopReason: model.stopReason };
      } finally {
        await runner.close();
        const saved = await sessions.getSession({ ...identity, sessionId: session.id });
        if (saved && model.stopReason !== "refused") {
          const events = saved.events;
          let answered = events.length - 1;
          while (
            answered >= history.length &&
            !events[answered]?.content?.parts?.some((part) => part.functionResponse)
          )
            answered--;
          if (complete || answered >= history.length)
            history = complete ? events : events.slice(0, answered + 1);
        }
      }
    },
    () => {
      history = [];
    }
  );
}
