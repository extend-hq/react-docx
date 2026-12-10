/**
 * The OpenAI SDK harness: the tool loop written out by hand, one streamed
 * model call at a time, over either of OpenAI's two APIs. `openaiApiOf` in
 * ./shared says which.
 *
 * The Responses API is the one OpenAI's own current models need. From GPT-5.4
 * on they take function tools over Chat Completions only with
 * `reasoning_effort` set to "none", which this harness does not send, and the
 * ones that cannot switch their reasoning off (GPT-6.2 Astra and Sol, GPT-6
 * Astra, GPT-6.1 Sol) take none there at all: OpenAI answers such a request
 * with an error. See https://developers.openai.com/api/docs/guides/reasoning
 * and https://developers.openai.com/api/docs/guides/migrate-to-responses.
 * It is also the one that shows a model's reasoning, as summaries, where the
 * model writes them and the organization is allowed them.
 *
 * Chat Completions is the one that OpenAI-compatible servers and gateways
 * implement, and those are what a custom address is for. It shows no
 * reasoning for OpenAI's own models; a compatible server that streams its
 * reasoning in a `reasoning_content` or `reasoning` field is shown.
 *
 * Over Responses nothing is kept on OpenAI's servers: every request says
 * `store: false` and carries the whole conversation. The history is the API's
 * own input items: the user's messages, and for each reply the items it was
 * made of, in their order, with an output item after each function call. The
 * SDK's `toResponseInputItem` turns a reply's item into the one to send back.
 * A reasoning model's reasoning comes back encrypted inside its reasoning
 * items, which is how it reaches the model again without being stored. See
 * https://developers.openai.com/api/docs/guides/conversation-state,
 * https://developers.openai.com/api/docs/guides/function-calling and, for
 * reasoning without stored responses, the reasoning guide above.
 *
 * Over Chat Completions the history is the SDK's message list, without the
 * system message, which is put in front on every call.
 *
 * A conversation that changes API half-way keeps its history: it is rewritten
 * in the other API's form, without the reasoning, which only Responses takes.
 */

import OpenAI from "openai";
import { toResponseInputItem } from "openai/lib/responses/ResponseInputItems";
import type { AgentToolResult } from "@extend-ai/react-docx-agent";

import { AgentHarnessError } from "../types";
import type {
  AgentConversation,
  AgentErrorKind,
  AgentOpenAIApi,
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
  apiKeyOf,
  baseURLOf,
  busyError,
  causeText,
  errorText,
  harnessError,
  incompleteReplyError,
  isOpenAIReasoningModel,
  isRecord,
  kindForStatus,
  maxStepsOf,
  notRunResult,
  openaiApiOf,
  readStream,
  refusesReasoningSummary,
  runToolCall,
  throwIfAborted,
  toolResultText,
  userText,
} from "./shared";

type ChatMessage = OpenAI.Chat.ChatCompletionMessageParam;
type ChatAssistantMessage = OpenAI.Chat.ChatCompletionAssistantMessageParam;
type ChatFinishReason = NonNullable<
  OpenAI.Chat.ChatCompletionChunk["choices"][number]["finish_reason"]
>;

/** What the history is made of over Responses: items of the API's input. */
type ResponseItem = OpenAI.Responses.ResponseInputItem;

interface ToolCall {
  /** The id the API gave the call, by which its result is sent back. */
  id: string;
  /** The id the call's events carry: the same, unless the API reused an id. */
  eventId: string;
  name: string;
}

/**
 * Makes the id a call's events carry. Ids are the API's to choose, and some
 * compatible servers give none, or the same ones in every reply. The events
 * of a turn need each call to have its own.
 */
type EventIdFor = (id: string, index: number) => string;

/**
 * One reply of the model. `ending` says what follows it: its tools are run
 * and the model is called again, or the turn ends, because the reply was the
 * last, was cut off at the output limit, or was declined.
 */
interface Step<Entry> {
  /** What the reply adds to the history. */
  entries: Entry[];
  /** The tool calls in it, whole or not. */
  calls: ToolCall[];
  ending: "tools" | "done" | "length" | "refused";
}

/** What the tool loop needs of an API: how to ask, and how to write the history. */
interface Wire<Entry> {
  user(text: string): Entry;
  /**
   * One model call: sends the history, reports the reply as it streams, and
   * resolves once the API has said how the reply ended.
   */
  reply(history: readonly Entry[], eventIdFor: EventIdFor): Promise<Step<Entry>>;
  result(call: ToolCall, result: AgentToolResult): Entry;
}

/**
 * What a reasoning model is asked for over Responses besides its reply, and
 * has been refused: see `openResponse`.
 */
interface RefusedExtras {
  summary: boolean;
  encryptedContent: boolean;
}

class OpenAIConversation implements AgentConversation {
  /** The API whose form the history is in: `messages` for chat, `items` for responses. */
  private api: AgentOpenAIApi = "responses";
  private messages: ChatMessage[] = [];
  private items: ResponseItem[] = [];
  private running = false;
  /** By model id: what one model is refused says nothing about the next. */
  private readonly refused = new Map<string, RefusedExtras>();

  reset(): void {
    this.messages = [];
    this.items = [];
  }

  async send(request: AgentTurnRequest): Promise<AgentTurnResult> {
    if (this.running) {
      throw busyError();
    }
    this.running = true;
    try {
      throwIfAborted(request.signal);
      const client = new OpenAI({
        apiKey: apiKeyOf(request.config),
        baseURL: baseURLOf(request.config),
        dangerouslyAllowBrowser: true,
      });
      const events = new ToolCallEvents(request);
      const usage = new TurnUsage(request);

      if (openaiApiOf(request.config) === "responses") {
        const reasoning = new ReasoningEvents(request);
        const refused = this.refusedFor(request.config.model);
        return await runTurn<ResponseItem>(request, this.historyFor("responses"), events, {
          user: (text) => ({ role: "user", content: text }),
          reply: (history, eventIdFor) =>
            streamResponse(
              client,
              request,
              history,
              { calls: events, reasoning, usage },
              refused,
              eventIdFor
            ),
          result: (call, result) => ({
            type: "function_call_output",
            call_id: call.id,
            output: resultText(result),
          }),
        });
      }
      return await runTurn<ChatMessage>(request, this.historyFor("chat"), events, {
        user: (text) => ({ role: "user", content: text }),
        reply: (history, eventIdFor) =>
          streamCompletion(client, request, history, events, usage, eventIdFor),
        // Each result goes back as a `tool` message of its own.
        result: (call, result) => ({
          role: "tool",
          tool_call_id: call.id,
          content: resultText(result),
        }),
      });
    } catch (error) {
      throw request.signal.aborted
        ? abortError(request.signal)
        : toHarnessError(error);
    } finally {
      this.running = false;
    }
  }

  /** The history in the form `api` takes, rewritten first if it was in the other. */
  private historyFor(api: "responses"): ResponseItem[];
  private historyFor(api: "chat"): ChatMessage[];
  private historyFor(api: AgentOpenAIApi): ResponseItem[] | ChatMessage[] {
    if (api !== this.api) {
      if (api === "responses") {
        this.items = itemsFromMessages(this.messages);
        this.messages = [];
      } else {
        this.messages = messagesFromItems(this.items);
        this.items = [];
      }
      this.api = api;
    }
    return api === "responses" ? this.items : this.messages;
  }

  private refusedFor(model: string): RefusedExtras {
    let refused = this.refused.get(model);
    if (!refused) {
      refused = { summary: false, encryptedContent: false };
      this.refused.set(model, refused);
    }
    return refused;
  }
}

export function createConversation(): AgentConversation {
  return new OpenAIConversation();
}

/**
 * One turn: the user's message, then model calls and the tools they ask for,
 * until a reply ends it. Whatever happens, `history` is left as something the
 * API takes back: a failed or stopped turn is cut back to its last complete
 * step, and every tool call in it has a result.
 */
async function runTurn<Entry>(
  request: AgentTurnRequest,
  history: Entry[],
  events: ToolCallEvents,
  wire: Wire<Entry>
): Promise<AgentTurnResult> {
  // Where the history goes back to if a model call fails: the start of the
  // turn until one of its steps is complete, then the end of that step.
  let settled = history.length;
  const usedIds = new Set<string>();

  try {
    const turnStart = history.length;
    history.push(wire.user(userText(request)));

    const maxSteps = maxStepsOf(request);
    for (let step = 0; step < maxSteps; step += 1) {
      const reply = await wire.reply(history, (id, index) => {
        const eventId =
          id && !usedIds.has(id) ? id : `call_${request.turnId}_${step}_${index}`;
        usedIds.add(eventId);
        return eventId;
      });

      if (reply.ending === "refused") {
        // Declined. The turn leaves the history, so that what was declined
        // is not sent again with every later message.
        events.abandonAll();
        history.length = turnStart;
        settled = turnStart;
        return { stopReason: "refused" };
      }

      history.push(...reply.entries);
      if (reply.ending === "tools") {
        for (const call of reply.calls) {
          let result: AgentToolResult;
          if (request.signal.aborted) {
            events.abandon(call.eventId);
            result = notRunResult(call.name, STOPPED_FIRST);
          } else {
            result = await runToolCall(request, events, call.eventId);
          }
          history.push(wire.result(call, result));
        }
        settled = history.length;
        throwIfAborted(request.signal);
        continue;
      }

      // The reply ends the turn. A tool call in it was cut off part-way, so
      // it is answered with an error instead of being run, which also leaves
      // a history the API accepts.
      events.abandonAll();
      for (const call of reply.calls) {
        history.push(wire.result(call, notRunResult(call.name, CUT_OFF)));
      }
      return { stopReason: reply.ending === "length" ? "length" : "done" };
    }
    return { stopReason: "max-steps" };
  } catch (error) {
    events.abandonAll();
    history.length = settled;
    throw error;
  }
}

/**
 * A tool's result as text. Neither API has a field that marks a result as an
 * error, so the text says it.
 */
function resultText(result: AgentToolResult): string {
  const text = toolResultText(result) || "(no output)";
  return result.isError ? `Error: ${text}` : text;
}

/**
 * A tool call's input as it goes into the history. Text that is not a JSON
 * object is not sent back as it is: servers that parse the arguments of
 * earlier calls would reject every later request because of it. The model
 * still gets its own text back, in the error result for that call.
 */
function argumentsToKeep(raw: string): string {
  try {
    return isRecord(JSON.parse(raw)) ? raw : "{}";
  } catch {
    return "{}";
  }
}

// --- The Responses API ---

/** What is known of one item of a reply, by the time the reply has ended. */
interface ReplyPart {
  /** The item as the API closed it, which is the form that is sent back. */
  item?: OpenAI.Responses.ResponseOutputItem;
  /** A message's text, as far as it arrived. */
  text: string;
  /** Set when the item is a function call. */
  call?: ToolCall;
}

/**
 * One model call over Responses. The reply is a list of output items (a
 * reasoning item, a message, function calls), each opened, filled in and
 * closed by events of its own, between events for the response as a whole.
 */
async function streamResponse(
  client: OpenAI,
  request: AgentTurnRequest,
  history: readonly ResponseItem[],
  report: { calls: ToolCallEvents; reasoning: ReasoningEvents; usage: TurnUsage },
  refused: RefusedExtras,
  eventIdFor: EventIdFor
): Promise<Step<ResponseItem>> {
  throwIfAborted(request.signal);
  const { calls: events, reasoning, usage } = report;
  const stream = await openResponse(client, request, history, refused);

  // The items of the reply, by their place in its output.
  const parts: Array<ReplyPart | undefined> = [];
  const partAt = (index: number): ReplyPart => (parts[index] ??= { text: "" });
  const callAt = (
    index: number,
    item: OpenAI.Responses.ResponseFunctionToolCall
  ): ToolCall => {
    const part = partAt(index);
    if (!part.call) {
      const eventId = eventIdFor(item.call_id, index);
      part.call = { id: item.call_id || eventId, eventId, name: item.name };
      reasoning.interrupted();
      events.start(eventId, item.name);
    }
    return part.call;
  };
  // A server that does not stream a call's arguments sends them whole, in
  // the events that close the call. They are reported then, as one piece.
  const wholeArguments = (index: number, text: string): void => {
    const call = parts[index]?.call;
    if (call && events.textOf(call.eventId) === "") {
      events.delta(call.eventId, text);
    }
  };

  const text = (delta: string): void => {
    if (delta) {
      reasoning.interrupted();
      request.onEvent({ type: "text", delta });
    }
  };

  let declined = false;
  let ended: OpenAI.Responses.Response | undefined;
  let incomplete = false;

  for await (const event of readStream(stream)) {
    // Events already received keep coming after an abort. They are not wanted.
    if (request.signal.aborted) {
      break;
    }
    switch (event.type) {
      case "response.output_item.added":
        if (event.item.type === "function_call") {
          const call = callAt(event.output_index, event.item);
          events.delta(call.eventId, event.item.arguments);
        }
        break;
      case "response.function_call_arguments.delta": {
        const call = parts[event.output_index]?.call;
        if (call) {
          events.delta(call.eventId, event.delta);
        }
        break;
      }
      case "response.function_call_arguments.done":
        wholeArguments(event.output_index, event.arguments);
        break;
      case "response.output_item.done": {
        const part = partAt(event.output_index);
        // The closed item is the one to send back: a reasoning item is only
        // certain to have the whole of its encrypted content by now.
        part.item = event.item;
        if (event.item.type === "function_call") {
          callAt(event.output_index, event.item);
          wholeArguments(event.output_index, event.item.arguments);
        } else if (event.item.type === "message") {
          const content = contentOf(event.item);
          declined ||= content.refusal;
          if (part.text === "") {
            // None of it was streamed, so it is shown now.
            part.text = content.text;
            text(content.text);
          }
        }
        break;
      }
      case "response.output_text.delta":
        partAt(event.output_index).text += event.delta;
        text(event.delta);
        break;
      case "response.refusal.delta":
        // The model's own words for declining: shown like any other text.
        declined = true;
        text(event.delta);
        break;
      // A summary of the reasoning comes in parts, each a paragraph.
      case "response.reasoning_summary_part.added":
        reasoning.part();
        break;
      case "response.reasoning_summary_text.delta":
      // The reasoning itself, which only some servers' models hand out.
      case "response.reasoning_text.delta":
        reasoning.delta(event.delta);
        break;
      case "response.completed":
        ended = event.response;
        break;
      case "response.incomplete":
        ended = event.response;
        incomplete = true;
        break;
      case "response.failed":
        throw failedResponseError(event.response);
      case "error":
        // The SDK throws this event itself where the server sends it under
        // its name. One that arrives as plain data gets as far as here.
        throw harnessError("openai", kindForLabel(event.code ?? ""), event.message);
      default:
        break;
    }
  }

  // The SDK ends the stream quietly when its request is aborted.
  throwIfAborted(request.signal);
  if (!ended) {
    throw incompleteReplyError("openai");
  }
  usage.add(ended.usage?.input_tokens, ended.usage?.output_tokens);

  const calls = parts.flatMap((part) => (part?.call ? [part.call] : []));
  const cutBy =
    incomplete || ended.status === "incomplete"
      ? (ended.incomplete_details?.reason ?? "unknown")
      : undefined;
  if (declined || cutBy === "content_filter") {
    return { entries: [], calls, ending: "refused" };
  }
  if (cutBy !== undefined) {
    // Stopped part-way, by the output limit above all. What there is of the
    // reply is kept as plain text and plain calls, without the ids that tie
    // an item to the unfinished response it was part of.
    return { entries: plainEntries(parts, events), calls, ending: "length" };
  }
  return {
    entries: entriesOf(parts, events),
    calls,
    ending: calls.length > 0 ? "tools" : "done",
  };
}

/**
 * Starts a model call over Responses.
 *
 * A reasoning model is asked for two things besides its reply: a summary of
 * its reasoning, to show, and the reasoning itself in encrypted form, to hand
 * back on the next call. Either can be turned down with a 400. OpenAI gives
 * summaries only to organizations it has verified, and a model that does not
 * reason takes neither. Such a request is made again without what was turned
 * down, and the conversation does not ask that model for it again.
 */
async function openResponse(
  client: OpenAI,
  request: AgentTurnRequest,
  history: readonly ResponseItem[],
  refused: RefusedExtras
) {
  for (;;) {
    try {
      return await client.responses.create(
        responseParams(request, history, refused),
        { signal: request.signal }
      );
    } catch (error) {
      if (!notesRefusal(error, request.config.model, refused)) {
        throw error;
      }
    }
  }
}

function responseParams(
  request: AgentTurnRequest,
  history: readonly ResponseItem[],
  refused: RefusedExtras
): OpenAI.Responses.ResponseCreateParamsStreaming {
  const reasons = isOpenAIReasoningModel(request.config.model);
  return {
    model: request.config.model,
    ...(request.system ? { instructions: request.system } : {}),
    input: [...history],
    ...(request.tools.length > 0
      ? {
          tools: request.tools.map((tool) => ({
            type: "function" as const,
            name: tool.name,
            description: tool.description,
            parameters: { ...tool.inputSchema },
            // Left out, the API tries to make a schema strict, which wants
            // every property required. The tools' schemas have optional
            // ones and are sent as they are.
            strict: false,
          })),
        }
      : {}),
    // Nothing is kept on OpenAI's servers: the conversation is in `input`.
    store: false,
    ...(reasons && !refused.encryptedContent
      ? { include: ["reasoning.encrypted_content" as const] }
      : {}),
    ...(reasons && !refused.summary
      ? { reasoning: { summary: "auto" as const } }
      : {}),
    stream: true,
  };
}

/**
 * Whether a failed request was turned down for one of the things a reasoning
 * model is asked for, which is then marked as refused. True means the request
 * is worth making again.
 */
function notesRefusal(
  error: unknown,
  model: string,
  refused: RefusedExtras
): boolean {
  if (
    !isOpenAIReasoningModel(model) ||
    !(error instanceof OpenAI.APIError) ||
    error.status !== 400
  ) {
    return false;
  }
  const said = `${error.param ?? ""} ${apiMessage(error)}`;
  if (
    !refused.encryptedContent &&
    (error.param === "include" || /encrypted[._ ]content/i.test(said))
  ) {
    // Only a model that does not reason turns this down, and such a model
    // takes no reasoning settings either.
    refused.encryptedContent = true;
    refused.summary = true;
    return true;
  }
  if (!refused.summary && refusesReasoningSummary(error.status, said)) {
    refused.summary = true;
    return true;
  }
  return false;
}

/** The text of a message item, and whether the model declined in it. */
function contentOf(item: OpenAI.Responses.ResponseOutputMessage): {
  text: string;
  refusal: boolean;
} {
  let text = "";
  let refusal = false;
  for (const part of item.content) {
    if (part.type === "output_text") {
      text += part.text;
    } else if (part.type === "refusal") {
      refusal = true;
    }
  }
  return { text, refusal };
}

/**
 * What a complete reply adds to the history: its items as the API closed
 * them, all of them and in their order, which is what the API asks to be
 * given back. A reasoning item goes back in front of the calls it led to.
 *
 * That only works for a reply whose items all arrived whole. One with a gap
 * is kept as plain text and plain calls instead: see `replayable`.
 */
function entriesOf(
  parts: ReadonlyArray<ReplyPart | undefined>,
  events: ToolCallEvents
): ResponseItem[] {
  const entries: ResponseItem[] = [];
  for (const part of parts) {
    if (!part) {
      continue;
    }
    const entry = replayable(part);
    if (entry === undefined) {
      return plainEntries(parts, events);
    }
    if (entry !== null) {
      entries.push(entry);
    }
  }
  return entries;
}

/**
 * One item of a reply as the item to send back, which the SDK's own helper
 * makes of it. Null where the helper says the item is not one to send back,
 * undefined where it cannot be sent back as it is.
 *
 * Nothing is stored, so a reasoning item without its encrypted content is an
 * id the API can no longer look up, and the items after it are tied to it by
 * their own ids.
 */
function replayable(part: ReplyPart): ResponseItem | null | undefined {
  const { item, call } = part;
  if (!item) {
    return undefined;
  }
  if (item.type === "reasoning" && !item.encrypted_content) {
    return undefined;
  }
  if (item.type === "function_call" && item.call_id !== call?.id) {
    return undefined;
  }
  try {
    return toResponseInputItem(
      item.type === "function_call"
        ? { ...item, arguments: argumentsToKeep(item.arguments) }
        : item
    );
  } catch {
    // An item of a kind this version of the SDK does not know.
    return undefined;
  }
}

/** A reply as text and calls only, with nothing that refers to the response it came in. */
function plainEntries(
  parts: ReadonlyArray<ReplyPart | undefined>,
  events: ToolCallEvents
): ResponseItem[] {
  const entries: ResponseItem[] = [];
  for (const part of parts) {
    if (part?.call) {
      entries.push({
        type: "function_call",
        call_id: part.call.id,
        name: part.call.name,
        arguments: argumentsToKeep(events.textOf(part.call.eventId)),
      });
    } else if (part?.text) {
      // OpenAI asks for a message's phase to be sent back with it.
      const phase = part.item?.type === "message" ? part.item.phase : undefined;
      entries.push({
        role: "assistant",
        content: part.text,
        ...(phase ? { phase } : {}),
      });
    }
  }
  return entries;
}

/** A response that ended as failed says why in its `error`. */
function failedResponseError(
  response: OpenAI.Responses.Response
): AgentHarnessError {
  const code: string = response.error?.code ?? "";
  let kind: AgentErrorKind = "bad-request";
  if (!code || /server_error|timeout/i.test(code)) {
    kind = "provider";
  } else if (/rate_limit|quota/i.test(code)) {
    kind = "rate-limit";
  }
  return harnessError(
    "openai",
    kind,
    response.error?.message || "the response failed without saying why"
  );
}

// --- The Chat Completions API ---

/** One model call over Chat Completions. */
async function streamCompletion(
  client: OpenAI,
  request: AgentTurnRequest,
  history: readonly ChatMessage[],
  events: ToolCallEvents,
  usage: TurnUsage,
  eventIdFor: EventIdFor
): Promise<Step<ChatMessage>> {
  throwIfAborted(request.signal);
  const messages: ChatMessage[] = request.system
    ? [{ role: "system", content: request.system }, ...history]
    : [...history];

  const stream = await client.chat.completions.create(
    {
      model: request.config.model,
      messages,
      ...(request.tools.length > 0
        ? {
            tools: request.tools.map((tool) => ({
              type: "function" as const,
              function: {
                name: tool.name,
                description: tool.description,
                parameters: { ...tool.inputSchema },
              },
            })),
          }
        : {}),
      stream: true,
      // Asks for a last chunk that carries the token counts of the call.
      stream_options: { include_usage: true },
    },
    { signal: request.signal }
  );

  let text = "";
  let refusal = "";
  let finishReason: ChatFinishReason | undefined;
  let promptTokens: number | undefined;
  let completionTokens: number | undefined;
  // The tool calls of this reply, in the order the API numbers them. A call
  // is announced once its id and name have both arrived; input that arrives
  // before then waits in `pending`.
  const pendingCalls: Array<{
    id: string;
    name: string;
    pending: string;
    eventId?: string;
  }> = [];
  const begin = (call: (typeof pendingCalls)[number], index: number): string => {
    const eventId = eventIdFor(call.id, index);
    call.eventId = eventId;
    events.start(eventId, call.name);
    events.delta(eventId, call.pending);
    call.pending = "";
    return eventId;
  };

  for await (const chunk of readStream(stream)) {
    // Chunks already received keep coming after an abort. They are not wanted.
    if (request.signal.aborted) {
      break;
    }
    if (chunk.usage) {
      promptTokens = chunk.usage.prompt_tokens;
      completionTokens = chunk.usage.completion_tokens;
    }
    // One reply is asked for, so there is one choice. The chunk with the
    // token counts has none.
    const choice = chunk.choices?.[0];
    if (!choice) {
      continue;
    }
    // A chunk that only closes the reply may come without a delta.
    const delta: Partial<typeof choice.delta> = choice.delta ?? {};

    const reasoning = reasoningOf(delta);
    if (reasoning) {
      request.onEvent({ type: "reasoning", delta: reasoning });
    }
    if (delta.content) {
      text += delta.content;
      request.onEvent({ type: "text", delta: delta.content });
    }
    if (delta.refusal) {
      // The model's own words for declining: shown like any other text.
      refusal += delta.refusal;
      request.onEvent({ type: "text", delta: delta.refusal });
    }
    for (const part of delta.tool_calls ?? []) {
      const index = indexOf(part, pendingCalls);
      const call = (pendingCalls[index] ??= { id: "", name: "", pending: "" });
      if (part.id) {
        call.id = part.id;
      }
      if (part.function?.name) {
        call.name = part.function.name;
      }
      call.pending += part.function?.arguments ?? "";
      if (call.eventId !== undefined) {
        events.delta(call.eventId, call.pending);
        call.pending = "";
      } else if (call.id && call.name) {
        begin(call, index);
      }
    }
    if (choice.finish_reason) {
      finishReason = choice.finish_reason;
    }
  }

  // The SDK ends the stream quietly when its request is aborted.
  throwIfAborted(request.signal);
  if (!finishReason) {
    throw incompleteReplyError("openai");
  }
  usage.add(promptTokens, completionTokens);

  const calls: ToolCall[] = [];
  const written: NonNullable<ChatAssistantMessage["tool_calls"]> = [];
  pendingCalls.forEach((call, index) => {
    // A call the server never gave an id is announced only now, and is
    // answered under the id its events carry.
    const eventId = call.eventId ?? begin(call, index);
    const id = call.id || eventId;
    calls.push({ id, eventId, name: call.name });
    written.push({
      id,
      type: "function",
      function: {
        name: call.name,
        arguments: argumentsToKeep(events.textOf(eventId)),
      },
    });
  });

  if (finishReason === "content_filter" || refusal) {
    return { entries: [], calls, ending: "refused" };
  }
  const message: ChatAssistantMessage =
    written.length === 0
      ? { role: "assistant", content: text }
      : { role: "assistant", content: text || null, tool_calls: written };
  const asksForTools =
    calls.length > 0 &&
    // "stop" with tool calls is what some compatible servers send in place
    // of "tool_calls". The reply is whole either way.
    (finishReason === "tool_calls" ||
      finishReason === "function_call" ||
      finishReason === "stop");
  if (asksForTools) {
    return { entries: [message], calls, ending: "tools" };
  }
  return {
    entries: [message],
    calls,
    ending: finishReason === "length" ? "length" : "done",
  };
}

/**
 * Which call of the reply a streamed piece belongs to. The API numbers them.
 * A server that leaves the number out is taken to send its calls one after
 * the other, each opening with its id.
 */
function indexOf(
  part: { index?: number; id?: string },
  calls: ReadonlyArray<{ id: string } | undefined>
): number {
  if (typeof part.index === "number") {
    return part.index;
  }
  const last = calls.length - 1;
  if (last < 0) {
    return 0;
  }
  const lastId = calls[last]?.id;
  return part.id && lastId && lastId !== part.id ? last + 1 : last;
}

/**
 * Reasoning text, where a server streams it. OpenAI's own Chat Completions
 * API does not; compatible servers do, in one of two fields that are not part
 * of the SDK's types.
 */
function reasoningOf(delta: object): string {
  const extra = delta as { reasoning_content?: unknown; reasoning?: unknown };
  if (typeof extra.reasoning_content === "string") {
    return extra.reasoning_content;
  }
  return typeof extra.reasoning === "string" ? extra.reasoning : "";
}

// --- From one API's history to the other's ---

/**
 * A Chat Completions history as Responses items. Only what this harness
 * writes into a history has to be read: text, calls and their results.
 */
function itemsFromMessages(messages: readonly ChatMessage[]): ResponseItem[] {
  const items: ResponseItem[] = [];
  for (const message of messages) {
    if (message.role === "user") {
      items.push({ role: "user", content: chatTextOf(message.content) });
    } else if (message.role === "assistant") {
      const text = chatTextOf(message.content);
      if (text) {
        items.push({ role: "assistant", content: text });
      }
      for (const call of message.tool_calls ?? []) {
        if (call.type === "function") {
          items.push({
            type: "function_call",
            call_id: call.id,
            name: call.function.name,
            arguments: call.function.arguments,
          });
        }
      }
    } else if (message.role === "tool") {
      items.push({
        type: "function_call_output",
        call_id: message.tool_call_id,
        output: chatTextOf(message.content),
      });
    }
  }
  return items;
}

/**
 * A Responses history as Chat Completions messages. The items of one reply
 * become one assistant message. Reasoning items have no place in it.
 */
function messagesFromItems(items: readonly ResponseItem[]): ChatMessage[] {
  const messages: ChatMessage[] = [];
  // The reply the items being read belong to.
  let reply: { text: string; calls: NonNullable<ChatAssistantMessage["tool_calls"]> } | undefined;
  const closeReply = (): void => {
    if (reply) {
      messages.push(
        reply.calls.length === 0
          ? { role: "assistant", content: reply.text }
          : { role: "assistant", content: reply.text || null, tool_calls: reply.calls }
      );
      reply = undefined;
    }
  };
  for (const item of items) {
    if (item.type === "function_call") {
      reply ??= { text: "", calls: [] };
      reply.calls.push({
        id: item.call_id,
        type: "function",
        function: { name: item.name, arguments: item.arguments },
      });
    } else if (item.type === "function_call_output") {
      closeReply();
      messages.push({
        role: "tool",
        tool_call_id: item.call_id ?? "",
        content: typeof item.output === "string" ? item.output : "",
      });
    } else if ("role" in item && (item.type === "message" || item.type === undefined)) {
      if (item.role === "user") {
        closeReply();
        messages.push({ role: "user", content: itemTextOf(item.content) });
      } else if (item.role === "assistant") {
        reply ??= { text: "", calls: [] };
        const text = itemTextOf(item.content);
        reply.text = reply.text && text ? `${reply.text}\n\n${text}` : reply.text || text;
      }
    }
  }
  closeReply();
  return messages;
}

/** The text of a chat message's content, which is a string wherever this harness wrote it. */
function chatTextOf(content: unknown): string {
  return typeof content === "string" ? content : "";
}

/** The text of a message item's content: a string, or parts of which some are text. */
function itemTextOf(
  content: string | ReadonlyArray<{ type: string; text?: unknown }>
): string {
  if (typeof content === "string") {
    return content;
  }
  let text = "";
  for (const part of content) {
    if (
      (part.type === "output_text" || part.type === "input_text") &&
      typeof part.text === "string"
    ) {
      text += part.text;
    }
  }
  return text;
}

// --- Failures ---

function toHarnessError(error: unknown): AgentHarnessError {
  if (error instanceof AgentHarnessError) {
    return error;
  }
  // A failure the stream itself reported is told by what the stream threw.
  const midReply = error instanceof BrokenStreamError;
  const thrown = midReply ? error.cause : error;
  // In this SDK a failed connection is an `APIError` too, so it is tested first.
  if (thrown instanceof OpenAI.APIConnectionError) {
    const detail =
      thrown instanceof OpenAI.APIConnectionTimeoutError
        ? "the request timed out"
        : causeText(thrown);
    return harnessError(
      "openai",
      "network",
      midReply
        ? `the connection was lost while the reply was arriving (${detail})`
        : detail,
      { cause: thrown }
    );
  }
  if (thrown instanceof OpenAI.APIError) {
    const status = typeof thrown.status === "number" ? thrown.status : undefined;
    return harnessError(
      "openai",
      status === undefined
        ? kindForLabel(`${thrown.type ?? ""} ${thrown.code ?? ""}`)
        : kindForStatus(status),
      apiMessage(thrown),
      { status, cause: thrown }
    );
  }
  if (midReply) {
    // Not something the API said: the connection died under the reply.
    return harnessError(
      "openai",
      "network",
      `the connection was lost while the reply was arriving (${errorText(thrown)})`,
      { cause: thrown }
    );
  }
  return harnessError("openai", "other", errorText(error), { cause: error });
}

/** What the API said went wrong, without the status the SDK puts in front. */
function apiMessage(error: InstanceType<typeof OpenAI.APIError>): string {
  const body: unknown = error.error;
  if (isRecord(body) && typeof body.message === "string" && body.message) {
    return body.message;
  }
  return error.message;
}

/**
 * An error that arrives inside a stream has no HTTP status, only a type or a
 * code: `label` is what there is of the two. Over Responses such an error is
 * an `error` event, which the SDK throws.
 */
function kindForLabel(label: string): AgentErrorKind {
  if (/auth|api_key|permission/i.test(label)) {
    return "auth";
  }
  if (/rate_limit|quota/i.test(label)) {
    return "rate-limit";
  }
  if (/invalid_request|invalid_prompt|not_found/i.test(label)) {
    return "bad-request";
  }
  return "provider";
}
